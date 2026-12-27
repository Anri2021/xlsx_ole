"""Data models for generic CFB/OLE inspection; no Office document parsers."""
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
    """Raw CFB Directory metadata, independent of semantic parsers."""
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
    """Object described by standard OLE records; original streams remain separate."""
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
    directory_entries: list[CfbDirectoryEntry] = field(default_factory=list)
