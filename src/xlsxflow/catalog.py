"""Build Arrow tables from the database-neutral XLSX inventory contract."""
from __future__ import annotations

from dataclasses import asdict, dataclass, is_dataclass, replace
from io import BytesIO
import json
from typing import Any, Mapping
import zipfile

from xlsxcontract import InventoryOptions, InventoryReport, SourceRecord, write_xlsx_inventory


@dataclass(frozen=True)
class ArrowCatalog:
    """Arrow view of XLSX/OPC metadata plus the exact original source bytes.

    Package-part binaries are deliberately not copied into Arrow by default.
    They remain in the original XLSX ZIP and can be fetched lazily with
    read_part_bytes when a destination explicitly needs an individual part.
    """

    source: SourceRecord
    tables: Mapping[str, Any]
    report: InventoryReport

    def read_part_bytes(self, part_name: str) -> bytes:
        """Read one exact OPC part from the preserved original XLSX ZIP."""
        if not isinstance(part_name, str) or not part_name:
            raise ValueError("part_name must be a non-empty string")
        try:
            with zipfile.ZipFile(BytesIO(self.source.raw_blob), "r") as archive:
                info = archive.getinfo(part_name)
                if info.is_dir():
                    raise IsADirectoryError(part_name)
                return archive.read(info)
        except KeyError as exc:
            raise FileNotFoundError(f"OPC package part not found: {part_name}") from exc
        except zipfile.BadZipFile as exc:
            raise ValueError("preserved source is not a readable XLSX/OPC ZIP package") from exc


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
    include_part_blobs: bool | None = None,
) -> ArrowCatalog:
    """Read standard XLSX/OPC and expose database-neutral records as Arrow.

    PyArrow and DataFusion are optional; the core XLSX/OPC reader remains
    dependency-free. The full original XLSX is retained once in catalog.source.
    By default, individual Package Part BLOBs are hashed/read incrementally but
    not copied into Arrow tables. Call catalog.read_part_bytes(name) for lazy
    access, or set include_part_blobs=True when the destination needs all
    decompressed bytes in the Arrow table itself.
    """
    effective_options = options or InventoryOptions()
    if not isinstance(effective_options, InventoryOptions):
        raise TypeError("options must be an InventoryOptions instance")
    if include_part_blobs is None:
        # The Arrow adapter uses the original ZIP as canonical BLOB storage.
        # Explicitly request include_part_blobs=True to duplicate package
        # members into Arrow columns.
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

    collector = _Collector()
    report = write_xlsx_inventory(
        source, collector, options=effective_options, source_id=source_id
    )
    if not collector.committed or collector.source is None:
        raise RuntimeError("XLSX inventory did not complete its sink transaction")

    source_row = asdict(collector.source)
    # The exact original XLSX is available through ArrowCatalog.source. Do not
    # duplicate it as a binary Arrow column.
    source_row.pop("raw_blob", None)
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
    return ArrowCatalog(collector.source, tables, report)
