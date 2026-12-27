"""Metadata-only mapping of an XLSX OLE placement.

The target-part BLOB is stored once in the package-parts table and is
referenced through target_part. No payload is selected or decoded.
"""
from __future__ import annotations
from dataclasses import dataclass

@dataclass(frozen=True)
class TabularObject:
    id: int
    type: str
    relationship_type: str | None
    target_part: str | None
    icon_part: str | None
    program_id: str | None
    external_target: str | None
    is_external: bool
    read_error: str | None
    object_kind: str | None
    shape_id: str | None
    anchor_type: str | None
    row_offset: int
    column_offset: int
    end_row: int | None
    end_column: int | None
    end_row_offset: int
    end_column_offset: int

def map_attachment(obj, object_id: int) -> TabularObject:
    return TabularObject(
        id=object_id,
        type=obj.relationship_type or "unknown",
        relationship_type=obj.relationship_type,
        target_part=obj.embedding_part,
        icon_part=obj.icon_part,
        program_id=obj.program_id,
        external_target=obj.external_target,
        is_external=bool(obj.is_external),
        read_error=obj.read_error,
        object_kind=obj.object_kind,
        shape_id=obj.shape_id,
        anchor_type=obj.anchor_type,
        row_offset=obj.row_offset,
        column_offset=obj.column_offset,
        end_row=obj.end_row,
        end_column=obj.end_column,
        end_row_offset=obj.end_row_offset,
        end_column_offset=obj.end_column_offset,
    )
