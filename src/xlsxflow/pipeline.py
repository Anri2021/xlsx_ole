"""Compile declarative mappings to SQL and stream DataFusion results to Arrow sinks."""
from __future__ import annotations

from typing import Any, Mapping

from .engine import DataFusionEngine
from .model import ConversionResult, DataTypeSpec, MappingPlan, TargetContract


_SQL_TYPES = {
    "bool": "BOOLEAN",
    "int8": "TINYINT",
    "int16": "SMALLINT",
    "int32": "INTEGER",
    "int64": "BIGINT",
    "uint8": "UTINYINT",
    "uint16": "USMALLINT",
    "uint32": "UINTEGER",
    "uint64": "UBIGINT",
    "float32": "FLOAT",
    "float64": "DOUBLE",
    "utf8": "VARCHAR",
    "binary": "BINARY",
    "date32": "DATE",
    "timestamp": "TIMESTAMP",
    "json": "VARCHAR",
}


def _sql_cast_type(logical_type: str | DataTypeSpec) -> str:
    if isinstance(logical_type, DataTypeSpec):
        if logical_type.kind == "decimal":
            return f"DECIMAL({logical_type.precision}, {logical_type.scale})"
        raise ValueError(f"DataFusion cast_to does not support structured type {logical_type.kind!r}")
    return _SQL_TYPES[logical_type]


def _quote_identifier(value: str) -> str:
    import re

    if not isinstance(value, str) or not re.fullmatch(r"[A-Za-z_][A-Za-z0-9_]*", value):
        raise ValueError(f"unsafe SQL identifier: {value!r}")
    return '"' + value.replace('"', '""') + '"'


def _sql_literal(value: Any) -> str:
    import math

    if value is None:
        return "NULL"
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, float) and not math.isfinite(value):
        raise ValueError("numeric mapping literals must be finite")
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return repr(value)
    if isinstance(value, str):
        return "'" + value.replace("'", "''") + "'"
    raise TypeError("mapping literals must be null, boolean, number, or string")


def compile_mapping_queries(
    catalog_tables: Mapping[str, Any],
    target: TargetContract,
    mapping: MappingPlan,
) -> dict[str, str]:
    """Compile field mappings and explicit casts into deterministic SQL projections."""
    queries: dict[str, str] = {}
    for relation_mapping in mapping.relations:
        if relation_mapping.source_relation not in catalog_tables:
            raise KeyError(f"source catalog has no relation {relation_mapping.source_relation!r}")
        target_relation = target.relation(relation_mapping.target_relation)
        source_table = catalog_tables[relation_mapping.source_relation]
        source_columns = set(source_table.column_names)
        target_columns = {column.name: column for column in target_relation.columns}
        projections = []
        seen: set[str] = set()
        for item in relation_mapping.projections:
            if item.target_column not in target_columns:
                raise KeyError(
                    f"target contract has no column "
                    f"{relation_mapping.target_relation}.{item.target_column}"
                )
            if item.target_column in seen:
                raise ValueError(f"duplicate projection for {item.target_column}")
            seen.add(item.target_column)
            if item.source_column is not None:
                if item.source_column not in source_columns:
                    raise KeyError(
                        f"source relation {relation_mapping.source_relation!r} "
                        f"has no column {item.source_column!r}"
                    )
                expression = _quote_identifier(item.source_column)
            else:
                expression = _sql_literal(item.literal)
            if item.cast_to is not None:
                if item.cast_to != target_columns[item.target_column].logical_type:
                    raise ValueError(
                        f"cast_to for {item.target_column!r} must match its target contract type "
                        f"({target_columns[item.target_column].logical_type!r})"
                    )
                sql_type = _sql_cast_type(item.cast_to)
                cast = "TRY_CAST" if mapping.lossy_conversion_policy == "null" else "CAST"
                expression = f"{cast}({expression} AS {sql_type})"
            if item.has_default:
                expression = f"COALESCE({expression}, {_sql_literal(item.default_value)})"
            expression += f" AS {_quote_identifier(item.target_column)}"
            projections.append(expression)
        required = {column.name for column in target_relation.columns}
        if seen != required:
            missing = sorted(required - seen)
            extra = sorted(seen - required)
            raise ValueError(
                f"mapping for {target_relation.name!r} must map every target column; "
                f"missing={missing}, extra={extra}"
            )
        query = (
            "SELECT " + ", ".join(projections)
            + " FROM " + _quote_identifier(relation_mapping.source_relation)
        )
        queries[relation_mapping.target_relation] = query
    return queries


def write_datafusion_results(
    catalog: Any,
    target_contract: TargetContract | Mapping[str, Any],
    mapping_plan: MappingPlan | Mapping[str, Any],
    sink: Any,
    *,
    engine: DataFusionEngine | None = None,
    batch_size: int | None = None,
) -> ConversionResult:
    """Run a schema-driven conversion and atomically stream Arrow batches to a sink.

    The destination adapter implements begin/write_batch/commit/rollback. No DB
    connection, table naming, SQL dialect or persistence policy is imposed here.
    """
    target = (
        target_contract if isinstance(target_contract, TargetContract)
        else TargetContract.from_dict(target_contract)
    )
    mapping = (
        mapping_plan if isinstance(mapping_plan, MappingPlan)
        else MappingPlan.from_dict(mapping_plan)
    )
    executor = engine or DataFusionEngine(batch_size=batch_size)
    executor.register_tables(catalog.tables)
    queries = compile_mapping_queries(catalog.tables, target, mapping)

    # Validate planned schemas even when a query returns zero batches. Without
    # this check an incompatible empty result could bypass validate_batch().
    for relation_name, sql in queries.items():
        target.validate_schema(relation_name, executor.schema(sql))

    # Produce portable plans before opening the destination transaction. These
    # plans are portable relational IR, not a serializer for arbitrary binaries.
    plans = {
        name: executor.substrait_json(sql)
        for name, sql in queries.items()
    }
    row_counts = {name: 0 for name in queries}
    batch_counts = {name: 0 for name in queries}
    begin_attempted = False
    try:
        begin_attempted = True
        sink.begin(catalog.source, target)
        for relation_name, sql in queries.items():
            for batch in executor.execute_batches(sql):
                target.validate_batch(relation_name, batch)
                sink.write_batch(relation_name, batch)
                row_counts[relation_name] += batch.num_rows
                batch_counts[relation_name] += 1
        sink.commit()
    except Exception:
        if begin_attempted:
            sink.rollback()
        raise
    return ConversionResult(
        source_id=catalog.source.source_id,
        source_sha256=catalog.source.sha256,
        target_relations=tuple(queries),
        row_counts=row_counts,
        batch_counts=batch_counts,
        substrait_plans=plans,
    )
