from __future__ import annotations

from dataclasses import dataclass, field
from datetime import datetime
from typing import Any


@dataclass(frozen=True)
class SignatureMatch:
    format_id: str
    offset: int
    signature: bytes
    extension: str | None = None


@dataclass
class ExtractedContent:
    format_id: str
    payload: bytes | None = None
    name: str | None = None
    text: str | None = None
    fields: dict[str, Any] = field(default_factory=dict)


@dataclass
class StreamRecord:
    path: tuple[str, ...]
    size: int
    blob: bytes | None = None
    parse_error: str | None = None
    clsid: str | None = None
    modified: datetime | None = None


@dataclass
class StorageRecord:
    path: tuple[str, ...]
    clsid: str | None = None
    modified: datetime | None = None


@dataclass
class OleEmbeddedObject:
    storage_path: tuple[str, ...]
    raw_blob: bytes | None = None
    name: str | None = None
    text: str | None = None
    payload_blob: bytes | None = None
    format_id: str | None = None
    status: str = "opaque"
    native_stream_path: tuple[str, ...] | None = None
    fields: dict[str, Any] = field(default_factory=dict)
    presentations: list[dict[str, Any]] = field(default_factory=list)


@dataclass
class OleParseResult:
    raw_blob: bytes
    object_type: str
    is_ole: bool
    status: str
    declared_name: str | None = None
    text: str | None = None
    format_id: str | None = None
    payload_blob: bytes | None = None
    streams: list[StreamRecord] = field(default_factory=list)
    errors: list[str] = field(default_factory=list)
    storages: list[StorageRecord] = field(default_factory=list)
    objects: list[OleEmbeddedObject] = field(default_factory=list)
    metadata: dict[str, Any] = field(default_factory=dict)
    container_info: dict[str, Any] = field(default_factory=dict)


@dataclass
class DocumentRecord:
    """A normalized piece of content extracted from a higher-level file format."""

    kind: str
    name: str | None = None
    text: str | None = None
    raw_blob: bytes | None = None
    payload_blob: bytes | None = None
    format_id: str | None = None
    status: str = "decoded"
    fields: dict[str, Any] = field(default_factory=dict)


@dataclass
class DocumentParseResult:
    """Common result type for MSG, MSI, BIFF/XLS and VBA decoders."""

    raw_blob: bytes
    format_id: str
    parser: str | None
    status: str
    metadata: dict[str, Any] = field(default_factory=dict)
    records: list[DocumentRecord] = field(default_factory=list)
    errors: list[str] = field(default_factory=list)


@dataclass(frozen=True)
class CellAddress:
    sheet_name: str
    row: int
    column: int


@dataclass
class XlsxSheet:
    index: int
    name: str
    part_name: str


@dataclass
class XlsxOleObject:
    ordinal: int
    sheet_name: str
    sheet_index: int
    row: int | None
    column: int | None
    relationship_type: str | None = None
    embedding_part: str | None = None
    icon_part: str | None = None
    program_id: str | None = None
    raw_blob: bytes | None = None
    icon_blob: bytes | None = None
    read_error: str | None = None
    relationship_id: str | None = None
    external_target: str | None = None
    is_external: bool = False
    row_offset: int = 0
    column_offset: int = 0
    shape_id: str | None = None

    @property
    def cell_address(self) -> CellAddress | None:
        if self.row is not None and self.column is not None:
            return CellAddress(self.sheet_name, self.row, self.column)
        return None
