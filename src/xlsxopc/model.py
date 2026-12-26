"""Typed records for parser-free XLSX/OPC inventory."""
from __future__ import annotations

from dataclasses import dataclass, field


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
    fields: dict = field(default_factory=dict)

    @property
    def cell_address(self) -> CellAddress | None:
        if self.row is not None and self.column is not None:
            return CellAddress(self.sheet_name, self.row, self.column)
        return None
