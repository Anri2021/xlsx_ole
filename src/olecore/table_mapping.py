"""Database-neutral mapping for one XLSX OLE relationship."""
from __future__ import annotations

from dataclasses import dataclass


@dataclass
class TabularObject:
    id: int
    type: str
    name: str | None
    text: str | None
    icon: bytes | None
    blob: bytes | None
    payload_blob: bytes | None
    format: str | None
    parse_status: str
    program_id: str | None = None
    relationship_type: str | None = None
    sheet_name: str | None = None
    row: int | None = None
    column: int | None = None
    external_target: str | None = None
    is_external: bool = False
    read_error: str | None = None


def map_attachment(obj, parsed, object_id: int) -> TabularObject:
    """Map an attachment without promoting ProgID to a user-facing file name."""
    return TabularObject(
        id=object_id,
        type=obj.relationship_type or "OLE",
        name=parsed.declared_name if parsed is not None else None,
        text=parsed.text if parsed is not None else None,
        icon=obj.icon_blob,
        blob=obj.raw_blob,
        payload_blob=parsed.payload_blob if parsed is not None else None,
        format=parsed.format_id if parsed is not None else None,
        parse_status=parsed.status if parsed is not None else "missing_embedding",
        program_id=obj.program_id,
        relationship_type=obj.relationship_type,
        sheet_name=obj.sheet_name,
        row=obj.row,
        column=obj.column,
        external_target=obj.external_target,
        is_external=obj.is_external,
        read_error=obj.read_error,
    )
