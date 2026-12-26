"""Typed records for parser-free XLSX/OPC inventory."""
from __future__ import annotations

from dataclasses import dataclass


@dataclass(frozen=True)
class XlsxSheetRecord:
    index: int
    name: str
    sheet_id: str | None
    state: str
    relationship_id: str | None
    relationship_type: str | None
    part_name: str | None


@dataclass(frozen=True)
class XlsxObjectRecord:
    object_id: str
    source_part: str
    relationship_id: str
    relationship_type: str
    target_part: str | None
    content_type: str | None
    object_kind: str
    sheet_name: str | None = None
    cell_reference: str | None = None
    shape_id: str | None = None
    program_id: str | None = None
    is_external: bool = False
    external_target: str | None = None
    size_bytes: int | None = None
    sha256: str | None = None
    read_status: str = "read"
    read_error: str | None = None


@dataclass(frozen=True)
class XlsxObjectBlob:
    object_id: str
    target_part: str
    content_type: str | None
    raw_blob: bytes
    size_bytes: int
    sha256: str
