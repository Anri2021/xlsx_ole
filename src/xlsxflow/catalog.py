"""Build Arrow tables from the database-neutral XLSX inventory contract."""
from __future__ import annotations

from dataclasses import asdict, dataclass, is_dataclass
import json
from typing import Any, Mapping

from xlsxcontract import InventoryOptions, InventoryReport, SourceRecord, write_xlsx_inventory


@dataclass(frozen=True)
class ArrowCatalog:
    source: SourceRecord
    tables: Mapping[str, Any]
    report: InventoryReport


class _Collector:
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
    return explicit.get(type(record).__name__, type(record).__name__.removesuffix("Record").lower() + "s")


def read_xlsx_arrow(
    source: Any,
    *,
    options: InventoryOptions | None = None,
    source_id: str | None = None,
) -> ArrowCatalog:
    """Read XLSX/OPC once and expose its neutral records as Arrow tables.

    PyArrow and DataFusion are optional; the core XLSX/OPC reader remains
    dependency-free. Binary ownership is unchanged: the source row and package
    parts own their bytes, while relationships and placements store references.

    This conversion path intentionally inventories only standard XLSX/OPC.
    """
    effective_options = options or InventoryOptions()
    if not isinstance(effective_options, InventoryOptions):
        raise TypeError("options must be an InventoryOptions instance")
    if effective_options.inspect_cfb_parts or effective_options.include_cfb_stream_blobs:
        raise ValueError(
            "xlsxflow is limited to standard XLSX/OPC inventory; "
            "CFB inspection and extracted stream blobs are outside this pipeline"
        )
    try:
        import pyarrow as pa
    except ImportError as exc:
        raise RuntimeError("read_xlsx_arrow requires the optional 'engine' extra") from exc

    collector = _Collector()
    report = write_xlsx_inventory(
        source, collector, options=effective_options, source_id=source_id
    )
    if not collector.committed or collector.source is None:
        raise RuntimeError("XLSX inventory did not complete its sink transaction")

    grouped: dict[str, list[dict[str, Any]]] = {
        "sources": [asdict(collector.source)]
    }
    for record in collector.records:
        if not is_dataclass(record):
            raise TypeError(f"inventory emitted unsupported record type: {type(record)!r}")
        row = {key: _arrow_value(value) for key, value in asdict(record).items()}
        grouped.setdefault(_table_name(record), []).append(row)

    tables = {
        name: pa.Table.from_pylist(rows)
        for name, rows in grouped.items()
    }
    return ArrowCatalog(collector.source, tables, report)
