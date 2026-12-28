"""Build in-memory or Parquet-staged Arrow relations from XLSX/OPC inventory."""
from __future__ import annotations

from collections.abc import Mapping
from dataclasses import asdict, dataclass, field, fields, is_dataclass, replace
from datetime import date, datetime
from io import BytesIO
import json
from pathlib import Path
import tempfile
from types import UnionType
from typing import Any, Union, get_args, get_origin, get_type_hints
import zipfile

from xlsxcontract import InventoryOptions, InventoryReport, SourceRecord, write_xlsx_inventory
from .model import ParquetRelation


@dataclass(frozen=True)
class ArrowCatalog:
    """Arrow view of XLSX/OPC metadata plus the exact original source bytes.

    In memory mode, each relation is a pyarrow.Table. In Parquet mode, each
    relation is a ParquetRelation registered lazily by DataFusion. The original
    XLSX is retained exactly once in source.raw_blob; package-part BLOB columns
    are omitted by default and can be fetched lazily with read_part_bytes().
    """

    source: SourceRecord
    tables: Mapping[str, Any]
    report: InventoryReport
    storage: str = "memory"
    _staging: Any = field(default=None, repr=False, compare=False)

    def read_part_bytes(self, part_name: str) -> bytes:
        """Read one exact OPC part from the preserved original XLSX ZIP."""
        if not isinstance(part_name, str) or not part_name:
            raise ValueError("part_name must be a non-empty string")
        try:
            with self.source.open() as source_stream:
                with zipfile.ZipFile(source_stream, "r") as archive:
                    info = archive.getinfo(part_name)
                    if info.is_dir():
                        raise IsADirectoryError(part_name)
                    return archive.read(info)
        except KeyError as exc:
            raise FileNotFoundError(f"OPC package part not found: {part_name}") from exc
        except zipfile.BadZipFile as exc:
            raise ValueError("preserved source is not a readable XLSX/OPC ZIP package") from exc

    def close(self) -> None:
        """Release temporary Parquet and file-backed source snapshots owned by this catalog."""
        if self._staging is not None:
            self._staging.cleanup()

    def __enter__(self) -> "ArrowCatalog":
        return self

    def __exit__(self, exc_type, exc, traceback) -> None:
        self.close()


class _Collector:
    """Compatibility collector for fully in-memory Arrow tables."""

    def __init__(self) -> None:
        self.source: SourceRecord | None = None
        self.records: list[Any] = []
        self.committed = False

    def begin(self, source: SourceRecord) -> None:
        self.source = source

    def write(self, record: Any) -> None:
        self.records.append(record)

    def commit(self) -> None:
        self.committed = True

    def rollback(self) -> None:
        self.source = None
        self.records.clear()
        self.committed = False


def _json_default(value: Any) -> Any:
    if isinstance(value, bytes):
        import base64
        return {"$base64": base64.b64encode(value).decode("ascii")}
    if hasattr(value, "isoformat"):
        return value.isoformat()
    if isinstance(value, (tuple, set)):
        return list(value)
    return str(value)


def _arrow_value(value: Any) -> Any:
    if isinstance(value, Mapping):
        return json.dumps(value, sort_keys=True, default=_json_default)
    if isinstance(value, tuple):
        return list(value)
    if isinstance(value, list):
        return [_arrow_value(item) for item in value]
    return value


def _table_name(record: Any) -> str:
    explicit = {
        "PackagePartRecord": "package_parts",
        "SheetRecord": "sheets",
        "RelationshipRecord": "relationships",
        "CellRecord": "cells",
        "StructureRecord": "structures",
        "EmbeddedObjectRecord": "embedded_objects",
        "ControlRecord": "controls",
        "DiagnosticRecord": "diagnostics",
        "CfbContainerRecord": "cfb_containers",
        "CfbDirectoryRecord": "cfb_directory",
        "CfbStorageRecord": "cfb_storages",
        "CfbStreamRecord": "cfb_streams",
    }
    return explicit.get(
        type(record).__name__,
        type(record).__name__.removesuffix("Record").lower() + "s",
    )


def _base_annotation(annotation: Any) -> Any:
    origin = get_origin(annotation)
    if origin in (Union, UnionType):
        candidates = [item for item in get_args(annotation) if item is not type(None)]
        return candidates[0] if candidates else Any
    return annotation


def _arrow_type(annotation: Any, pa: Any) -> Any:
    """Map the stable xlsxcontract dataclass annotations to Parquet-safe Arrow types."""
    annotation = _base_annotation(annotation)
    origin = get_origin(annotation)
    if annotation is Any or origin in (dict, Mapping):
        return pa.string()
    if origin in (tuple, list):
        return pa.list_(pa.string())
    if annotation is str:
        return pa.string()
    if annotation is bytes:
        return pa.binary()
    if annotation is bool:
        return pa.bool_()
    if annotation is int:
        return pa.int64()
    if annotation is float:
        return pa.float64()
    if annotation is datetime:
        return pa.timestamp("us")
    if annotation is date:
        return pa.date32()
    return pa.string()


def _record_schema(record: Any, pa: Any, *, exclude_fields: set[str] | None = None) -> Any:
    hints = get_type_hints(type(record))
    excluded = exclude_fields or set()
    return pa.schema([
        pa.field(item.name, _arrow_type(hints.get(item.name, Any), pa), nullable=True)
        for item in fields(record)
        if item.name not in excluded
    ])


class _ParquetCollector:
    """Transactional CatalogSink that writes bounded record batches to Parquet."""

    def __init__(
        self,
        directory: str | Path,
        *,
        batch_size: int,
        include_part_blobs: bool = False,
    ) -> None:
        import pyarrow as pa
        import pyarrow.parquet as pq

        self.pa = pa
        self.pq = pq
        self.directory = Path(directory)
        self.batch_size = batch_size
        self.include_part_blobs = include_part_blobs
        self.source: SourceRecord | None = None
        self.buffers: dict[str, list[dict[str, Any]]] = {}
        self.schemas: dict[str, Any] = {}
        self.writers: dict[str, Any] = {}
        self.row_counts: dict[str, int] = {}
        self.relations: dict[str, ParquetRelation] = {}
        self.committed = False
        self.active = False

    def begin(self, source: SourceRecord) -> None:
        if self.active:
            raise RuntimeError("Parquet collector transaction is already active")
        self.source = source
        self.active = True
        schema = self.pa.schema([
            self.pa.field("source_id", self.pa.string(), nullable=False),
            self.pa.field("file_name", self.pa.string(), nullable=True),
            self.pa.field("byte_size", self.pa.int64(), nullable=False),
            self.pa.field("sha256", self.pa.string(), nullable=False),
        ])
        row = {
            "source_id": source.source_id,
            "file_name": source.file_name,
            "byte_size": source.byte_size,
            "sha256": source.sha256,
        }
        table = self.pa.Table.from_pylist([row], schema=schema)
        path = self.directory / "sources.parquet"
        self.pq.write_table(table, path, compression="zstd")
        self.relations["sources"] = ParquetRelation(
            str(path), tuple(schema.names), 1
        )

    def write(self, record: Any) -> None:
        if not self.active:
            raise RuntimeError("Parquet collector requires an active transaction")
        if not is_dataclass(record):
            raise TypeError(f"inventory emitted unsupported record type: {type(record)!r}")
        name = _table_name(record)
        if name not in self.schemas:
            excluded = (
                {"raw_blob"}
                if name == "package_parts" and not self.include_part_blobs
                else set()
            )
            schema = _record_schema(record, self.pa, exclude_fields=excluded)
            self.schemas[name] = schema
            self.buffers[name] = []
            self.row_counts[name] = 0
            self.writers[name] = self.pq.ParquetWriter(
                self.directory / f"{name}.parquet",
                schema,
                compression="zstd",
                use_dictionary=True,
            )
        row = {key: _arrow_value(value) for key, value in asdict(record).items()}
        if name == "package_parts" and not self.include_part_blobs:
            row.pop("raw_blob", None)
        self.buffers[name].append(row)
        if len(self.buffers[name]) >= self.batch_size:
            self._flush(name)

    def _flush(self, name: str) -> None:
        rows = self.buffers.get(name)
        if not rows:
            return
        table = self.pa.Table.from_pylist(rows, schema=self.schemas[name])
        self.writers[name].write_table(table, row_group_size=self.batch_size)
        self.row_counts[name] += len(rows)
        rows.clear()

    def commit(self) -> None:
        if not self.active:
            raise RuntimeError("Parquet collector requires an active transaction")
        try:
            for name in tuple(self.writers):
                self._flush(name)
            for writer in self.writers.values():
                writer.close()
            self.relations.update({
                name: ParquetRelation(
                    str(self.directory / f"{name}.parquet"),
                    tuple(self.schemas[name].names),
                    self.row_counts[name],
                )
                for name in self.writers
            })
            self.committed = True
            self.active = False
        except Exception:
            self.rollback()
            raise

    def rollback(self) -> None:
        for writer in self.writers.values():
            try:
                writer.close()
            except Exception:
                pass
        self.writers.clear()
        self.buffers.clear()
        self.schemas.clear()
        self.relations.clear()
        self.source = None
        self.active = False
        self.committed = False


def read_xlsx_arrow(
    source: Any,
    *,
    options: InventoryOptions | None = None,
    source_id: str | None = None,
    include_part_blobs: bool | None = None,
    storage: str = "memory",
    source_storage: str = "memory",
    batch_size: int = 32_768,
    staging_directory: str | Path | None = None,
) -> ArrowCatalog:
    """Read standard XLSX/OPC into memory or Parquet-staged relations.

    storage="memory" returns in-memory Arrow tables. storage="parquet" streams
    inventory rows into bounded Parquet row groups for lazy DataFusion scans.

    source_storage="memory" retains the exact source bytes in SourceRecord.raw_blob
    for backwards compatibility. source_storage="file" snapshots the original
    XLSX to a catalog-owned temporary file while hashing it in 1 MiB chunks.
    ZIP/XML readers then open that file directly, avoiding a second full-size
    in-memory copy. Use the returned catalog as a context manager in file mode.

    Package-part BLOB columns are omitted by default; call read_part_bytes() for
    one opaque part, or explicitly set include_part_blobs=True to copy all
    decompressed part payloads into the catalog.
    """
    if storage not in {"memory", "parquet"}:
        raise ValueError("storage must be 'memory' or 'parquet'")
    if source_storage not in {"memory", "file"}:
        raise ValueError("source_storage must be 'memory' or 'file'")
    if not isinstance(batch_size, int) or isinstance(batch_size, bool) or batch_size < 1:
        raise ValueError("batch_size must be a positive integer")

    effective_options = options or InventoryOptions()
    if not isinstance(effective_options, InventoryOptions):
        raise TypeError("options must be an InventoryOptions instance")
    if include_part_blobs is None:
        include_part_blobs = False
    if not isinstance(include_part_blobs, bool):
        raise TypeError("include_part_blobs must be boolean")
    effective_options = replace(
        effective_options,
        include_package_part_blobs=include_part_blobs,
    )
    if effective_options.inspect_cfb_parts or effective_options.include_cfb_stream_blobs:
        raise ValueError(
            "xlsxflow is limited to standard XLSX/OPC inventory; "
            "CFB inspection and extracted stream blobs are outside this pipeline"
        )
    try:
        import pyarrow as pa
    except ImportError as exc:
        raise RuntimeError("read_xlsx_arrow requires the optional 'engine' extra") from exc

    staging_parent = Path(staging_directory) if staging_directory is not None else None
    if staging_parent is not None:
        staging_parent.mkdir(parents=True, exist_ok=True)

    temporary = None
    if storage == "parquet" or source_storage == "file":
        temporary = tempfile.TemporaryDirectory(
            prefix="xlsxflow-parquet-" if storage == "parquet" else "xlsxflow-source-",
            dir=str(staging_parent) if staging_parent is not None else None,
        )
    source_directory = temporary.name if source_storage == "file" and temporary is not None else None

    if storage == "parquet":
        collector = _ParquetCollector(
            temporary.name,
            batch_size=batch_size,
            include_part_blobs=include_part_blobs,
        )
        try:
            report = write_xlsx_inventory(
                source,
                collector,
                options=effective_options,
                source_id=source_id,
                source_storage=source_storage,
                source_directory=source_directory,
            )
            if not collector.committed or collector.source is None:
                raise RuntimeError("XLSX inventory did not complete its Parquet transaction")
            return ArrowCatalog(
                collector.source,
                dict(collector.relations),
                report,
                storage="parquet",
                _staging=temporary,
            )
        except Exception:
            collector.rollback()
            if temporary is not None:
                temporary.cleanup()
            raise

    collector = _Collector()
    try:
        report = write_xlsx_inventory(
            source,
            collector,
            options=effective_options,
            source_id=source_id,
            source_storage=source_storage,
            source_directory=source_directory,
        )
        if not collector.committed or collector.source is None:
            raise RuntimeError("XLSX inventory did not complete its sink transaction")

        source_row = asdict(collector.source)
        # The exact original XLSX is available through ArrowCatalog.source. Do not
        # duplicate it as a binary Arrow column or expose a temporary filesystem path.
        source_row.pop("raw_blob", None)
        source_row.pop("source_path", None)
        grouped: dict[str, list[dict[str, Any]]] = {"sources": [source_row]}
        for record in collector.records:
            if not is_dataclass(record):
                raise TypeError(f"inventory emitted unsupported record type: {type(record)!r}")
            row = {key: _arrow_value(value) for key, value in asdict(record).items()}
            if type(record).__name__ == "PackagePartRecord" and not include_part_blobs:
                row.pop("raw_blob", None)
            grouped.setdefault(_table_name(record), []).append(row)

        tables = {
            name: pa.Table.from_pylist(rows)
            for name, rows in grouped.items()
        }
        return ArrowCatalog(
            collector.source,
            tables,
            report,
            storage="memory",
            _staging=temporary,
        )
    except Exception:
        collector.rollback()
        if temporary is not None:
            temporary.cleanup()
        raise
