"""Versioned, database-neutral records emitted by the XLSX helper libraries."""
from __future__ import annotations
from dataclasses import dataclass
from datetime import datetime
import io
from pathlib import Path
from typing import Any, Iterator, Mapping, Protocol, TypeAlias, runtime_checkable
CONTRACT_VERSION = "1.0"

@dataclass(frozen=True)
class SourceRecord:
    """Exact source XLSX, held in memory or in a catalog-owned snapshot file."""
    source_id: str
    file_name: str | None
    byte_size: int
    sha256: str
    raw_blob: bytes | None
    source_path: str | None = None

    def open(self):
        """Open the preserved source bytes without requiring an in-memory copy."""
        if self.raw_blob is not None:
            return io.BytesIO(self.raw_blob)
        if self.source_path is not None:
            return Path(self.source_path).open("rb")
        raise RuntimeError("source record has neither raw_blob nor source_path")

    def read_bytes(self) -> bytes:
        """Materialize the exact source bytes when a destination requires one BLOB."""
        if self.raw_blob is not None:
            return self.raw_blob
        if self.source_path is not None:
            return Path(self.source_path).read_bytes()
        raise RuntimeError("source record has neither raw_blob nor source_path")

    def iter_chunks(self, chunk_size: int = 1024 * 1024) -> Iterator[bytes]:
        """Yield the original source in bounded chunks."""
        if not isinstance(chunk_size, int) or isinstance(chunk_size, bool) or chunk_size < 1:
            raise ValueError("chunk_size must be a positive integer")
        if self.raw_blob is not None:
            for offset in range(0, len(self.raw_blob), chunk_size):
                yield self.raw_blob[offset:offset + chunk_size]
            return
        if self.source_path is None:
            raise RuntimeError("source record has neither raw_blob nor source_path")
        with Path(self.source_path).open("rb") as stream:
            while True:
                chunk = stream.read(chunk_size)
                if not chunk:
                    break
                yield chunk

@dataclass(frozen=True)
class PackagePartRecord:
    """One OPC part. This is the sole default owner of that part blob."""
    source_id: str
    part_name: str
    content_type: str | None
    compression: str
    compressed_size: int
    byte_size: int
    crc32: int
    sha256: str | None
    raw_blob: bytes | None
    read_status: str
    read_error: str | None

@dataclass(frozen=True)
class SheetRecord:
    source_id: str
    sheet_index: int
    name: str
    sheet_id: str | None
    state: str
    relationship_id: str | None
    relationship_type: str | None
    part_name: str | None

@dataclass(frozen=True)
class RelationshipRecord:
    source_id: str
    ordinal: int
    relationship_part: str
    source_part: str
    relationship_id: str
    relationship_type: str
    target: str
    target_mode: str | None
    is_external: bool
    resolved_target: str | None
    read_status: str
    read_error: str | None

@dataclass(frozen=True)
class CellRecord:
    source_id: str
    sheet_index: int
    sheet_name: str
    sheet_part: str
    cell_reference: str
    row: int
    column: int
    cell_type: str | None
    style_id: int | None
    formula: str | None
    formula_attributes: Mapping[str, str]
    has_formula: bool
    value_raw: str | None
    value_text: str | None
    shared_string_index: int | None
    has_inline_string: bool

@dataclass(frozen=True)
class StructureRecord:
    source_id: str
    source_part: str
    sheet_index: int | None
    sheet_name: str | None
    ordinal: int
    element_path: str
    element_name: str
    attributes: Mapping[str, str]
    text: str | None
    relationship_id: str | None
    relationship_target: str | None
    relationship_external: bool | None

@dataclass(frozen=True)
class EmbeddedObjectRecord:
    """Metadata and a foreign-key reference, never a second copy of object bytes."""
    source_id: str
    object_id: str
    source_part: str
    relationship_id: str
    relationship_type: str | None
    target_part: str | None
    content_type: str | None
    object_kind: str
    sheet_name: str | None
    cell_reference: str | None
    row: int | None
    column: int | None
    row_offset: int
    column_offset: int
    end_row: int | None
    end_column: int | None
    end_row_offset: int
    end_column_offset: int
    anchor_type: str | None
    shape_id: str | None
    program_id: str | None
    icon_part: str | None
    is_external: bool
    external_target: str | None
    size_bytes: int | None
    sha256: str | None
    read_status: str
    read_error: str | None

@dataclass(frozen=True)
class ControlRecord:
    """Control metadata; binary/XML content is referenced by package part names."""
    source_id: str
    control_id: str
    ordinal: int
    sheet_index: int
    sheet_name: str
    name: str | None
    shape_id: str | None
    relationship_id: str | None
    control_part: str | None
    binary_part: str | None
    properties_part: str | None
    control_type: str | None
    row: int | None
    column: int | None
    external_target: str | None
    fields: Mapping[str, Any]
    read_error: str | None

@dataclass(frozen=True)
class DiagnosticRecord:
    source_id: str
    diagnostic_id: str
    scope: str
    record_id: str
    severity: str
    code: str
    message: str

@dataclass(frozen=True)
class CfbContainerRecord:
    source_id: str
    part_name: str
    byte_size: int
    sha256: str | None
    status: str
    container_info: Mapping[str, Any]
    metadata: Mapping[str, Any]
    errors: tuple[str, ...]

@dataclass(frozen=True)
class CfbDirectoryRecord:
    source_id: str
    container_part: str
    directory_id: int
    path: tuple[str, ...] | None
    name: str | None
    entry_type: int
    entry_type_name: str
    clsid: str | None
    stream_size: int
    fields: Mapping[str, Any]

@dataclass(frozen=True)
class CfbStorageRecord:
    source_id: str
    container_part: str
    path: tuple[str, ...]
    clsid: str | None
    created: datetime | None
    modified: datetime | None
    directory_id: int | None

@dataclass(frozen=True)
class CfbStreamRecord:
    """A stream reference; raw_blob is opt-in to avoid duplicating container bytes."""
    source_id: str
    container_part: str
    path: tuple[str, ...]
    size: int
    sha256: str | None
    read_status: str
    read_error: str | None
    clsid: str | None
    created: datetime | None
    modified: datetime | None
    directory_id: int | None
    raw_blob: bytes | None = None

CatalogRecord: TypeAlias = (
    PackagePartRecord | SheetRecord | RelationshipRecord | CellRecord
    | StructureRecord | EmbeddedObjectRecord | ControlRecord | DiagnosticRecord
    | CfbContainerRecord | CfbDirectoryRecord | CfbStorageRecord | CfbStreamRecord
)

@runtime_checkable
class CatalogSink(Protocol):
    """Transactional, database-neutral destination contract.

    begin() opens one transaction and records the source row. write() receives
    records in dependency order. commit() makes the import visible atomically;
    rollback() discards all writes after begin().
    """
    def begin(self, source: SourceRecord) -> None: ...
    def write(self, record: CatalogRecord) -> None: ...
    def commit(self) -> None: ...
    def rollback(self) -> None: ...

@dataclass(frozen=True)
class InventoryOptions:
    max_entries: int = 100_000
    max_total_uncompressed: int = 512 * 1024 * 1024
    max_xml_size: int = 16 * 1024 * 1024
    max_part_size: int | None = None
    max_object_size: int | None = 64 * 1024 * 1024
    max_structure_elements: int = 2_000_000
    inspect_cfb_parts: bool = False
    include_cfb_stream_blobs: bool = False
    max_cfb_stream_bytes: int | None = 64 * 1024 * 1024
    max_cfb_total_stream_bytes: int | None = 256 * 1024 * 1024
    max_cfb_directory_entries: int | None = 100_000
    include_package_part_blobs: bool = True

@dataclass(frozen=True)
class InventoryReport:
    source_id: str
    file_name: str | None
    source_size_bytes: int
    source_sha256: str
    package_part_count: int
    sheet_count: int
    relationship_count: int
    cell_count: int
    structure_count: int
    embedded_object_count: int
    control_count: int
    cfb_container_count: int
    records_written: int
    diagnostic_count: int
    complete: bool
    incomplete_reasons: tuple[str, ...]

__all__ = [
    "CONTRACT_VERSION", "SourceRecord", "PackagePartRecord", "SheetRecord",
    "RelationshipRecord", "CellRecord", "StructureRecord", "EmbeddedObjectRecord",
    "ControlRecord", "DiagnosticRecord", "CfbContainerRecord", "CfbDirectoryRecord",
    "CfbStorageRecord", "CfbStreamRecord", "CatalogRecord", "CatalogSink",
    "InventoryOptions", "InventoryReport",
]
