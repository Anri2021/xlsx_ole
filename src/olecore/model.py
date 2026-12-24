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


@dataclass(frozen=True)
class CfbDirectoryEntry:
    """Raw CFB Directory metadata, independent of application parsers."""

    directory_id: int
    name: str | None
    raw_name: bytes
    name_length: int
    entry_type: int
    entry_type_name: str
    color: int
    color_name: str | None
    left_sibling_id: int | None
    right_sibling_id: int | None
    child_id: int | None
    clsid: str | None
    state_bits: int
    created_filetime: int | None
    modified_filetime: int | None
    start_sector: int
    stream_size: int
    stream_size_low: int
    stream_size_high: int
    path: tuple[str, ...] | None = None
    is_referenced: bool | None = None
    parse_error: str | None = None
    link_errors: tuple[str, ...] = ()
    validation_errors: tuple[str, ...] = ()
    is_mini_stream: bool = False
    sector_chain_kind: str | None = None
    sector_chain: tuple[int, ...] = ()
    sector_chain_expected_count: int | None = None
    sector_chain_file_offsets: tuple[int | None, ...] = ()
    sector_chain_status: str = "not_applicable"
    sector_chain_mapping_status: str = "not_applicable"
    sector_chain_overlap_errors: tuple[str, ...] = ()


@dataclass
class ExtractedContent:
    """Output of an optional format parser; payload is deliberately optional."""

    format_id: str
    payload: bytes | None = None
    name: str | None = None
    text: str | None = None
    fields: dict[str, Any] = field(default_factory=dict)
    source_streams: tuple[tuple[str, ...], ...] = ()
    decoder_id: str | None = None
    status: str = "decoded"
    priority: int = 0


@dataclass
class StreamRecord:
    path: tuple[str, ...]
    size: int
    blob: bytes | None = None
    parse_error: str | None = None
    clsid: str | None = None
    modified: datetime | None = None
    created: datetime | None = None
    sha256: str | None = None
    read_status: str = "read"
    directory_id: int | None = None


@dataclass
class StorageRecord:
    path: tuple[str, ...]
    clsid: str | None = None
    modified: datetime | None = None
    created: datetime | None = None
    directory_id: int | None = None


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
    # Stable, descriptive relationships. These are additive and do not replace
    # the original storage/stream paths or byte blobs.
    object_id: str | None = None
    parent_object_id: str | None = None
    object_kind: str | None = None
    clsid: str | None = None
    prog_id: str | None = None
    source_moniker: dict[str, Any] | None = None
    nesting_level: int = 0
    nested_objects: list["OleEmbeddedObject"] = field(default_factory=list)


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
    decoded_formats: list[ExtractedContent] = field(default_factory=list)
    directory_entries: list[CfbDirectoryEntry] = field(default_factory=list)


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
    object_kind: str = "unknown"
    anchor_type: str | None = None
    end_row: int | None = None
    end_column: int | None = None
    end_row_offset: int = 0
    end_column_offset: int = 0

    @property
    def cell_address(self) -> CellAddress | None:
        if self.row is not None and self.column is not None:
            return CellAddress(self.sheet_name, self.row, self.column)
        return None


@dataclass
class XlsxControl:
    """Static metadata and raw parts for an Excel form/ActiveX control."""

    ordinal: int
    sheet_name: str
    sheet_index: int
    name: str | None = None
    shape_id: str | None = None
    relationship_id: str | None = None
    control_part: str | None = None
    binary_part: str | None = None
    properties_part: str | None = None
    control_type: str | None = None
    raw_control: bytes | None = None
    raw_binary: bytes | None = None
    raw_properties: bytes | None = None
    row: int | None = None
    column: int | None = None
    external_target: str | None = None
    read_error: str | None = None
    fields: dict[str, Any] = field(default_factory=dict)

    @property
    def cell_address(self) -> CellAddress | None:
        if self.row is not None and self.column is not None:
            return CellAddress(self.sheet_name, self.row, self.column)
        return None
