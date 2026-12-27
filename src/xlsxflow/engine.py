"""Apache DataFusion execution wrapper with Substrait plan export."""
from __future__ import annotations

from typing import Any, Mapping


class DataFusionEngine:
    """A small adapter around DataFusion's Arrow-native query engine.

    DataFusion is loaded lazily so importing xlsxflow does not force users to
    install the optional execution engine. Registered source tables are replaced
    atomically at the wrapper level when the engine is reused for another run.
    """

    def __init__(self, *, batch_size: int | None = None) -> None:
        try:
            import pyarrow as pa
            from datafusion import SessionConfig, SessionContext
        except ImportError as exc:
            raise RuntimeError(
                "DataFusion execution requires the optional dependencies: "
                "pip install olecore-xlsx[engine]"
            ) from exc
        if batch_size is not None and (
            not isinstance(batch_size, int) or isinstance(batch_size, bool) or batch_size < 1
        ):
            raise ValueError("batch_size must be a positive integer")
        config = SessionConfig()
        if batch_size is not None:
            config = config.set("datafusion.execution.batch_size", str(batch_size))
        self._pa = pa
        self.context = SessionContext(config)
        self._registered_tables: set[str] = set()

    def register_tables(self, tables: Mapping[str, Any]) -> None:
        """Replace the catalog tables registered by the previous call."""
        prepared = []
        for name, table in tables.items():
            if not isinstance(name, str) or not name.replace("_", "").isalnum():
                raise ValueError(f"invalid Arrow table name: {name!r}")
            if not isinstance(table, self._pa.Table):
                raise TypeError(f"{name!r} must be a pyarrow.Table")
            batches = table.to_batches()
            if not batches:
                batches = [self._pa.RecordBatch.from_pylist([], schema=table.schema)]
            prepared.append((name, [batches]))

        # Remove only tables registered by this wrapper; leave unrelated
        # session catalog objects untouched.
        for name in tuple(self._registered_tables):
            self.context.deregister_table(name)
        self._registered_tables.clear()

        for name, partitions in prepared:
            self.context.register_record_batches(name, partitions)
            self._registered_tables.add(name)

    def query(self, sql: str) -> Any:
        if not isinstance(sql, str) or not sql.strip():
            raise ValueError("SQL query must be a non-empty string")
        return self.context.sql(sql)

    def substrait_json(self, sql: str) -> str:
        from datafusion.substrait import Producer

        dataframe = self.query(sql)
        plan = Producer.to_substrait_plan(dataframe.logical_plan(), self.context)
        return plan.to_json()

    def substrait_bytes(self, sql: str) -> bytes:
        from datafusion.substrait import Producer

        dataframe = self.query(sql)
        plan = Producer.to_substrait_plan(dataframe.logical_plan(), self.context)
        return plan.encode()

    def execute_batches(self, sql: str):
        """Yield Arrow batches incrementally; the full query result is not collected."""
        dataframe = self.query(sql)
        for stream in dataframe.execute_stream_partitioned():
            for batch in stream:
                yield batch.to_pyarrow()
