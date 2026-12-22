"""Bounded inventory parser for BIFF OBJ and Escher drawing records.

This extracts stable identifiers and anchors from legacy XLS drawing streams.
It deliberately does not attempt to render shapes or infer an embedded payload
from a shape id; callers can correlate these records with CFB storages.
"""
from __future__ import annotations

import struct
from typing import Any


class BiffDrawingError(ValueError):
    """Invalid or truncated BIFF drawing record stream."""


BIFF_NAMES = {
    0x005D: "OBJ", 0x00EC: "MSODRAWING", 0x00EB: "MSODRAWINGGROUP",
    0x00ED: "MSODRAWINGSELECTION", 0x01B6: "TXO",
    0x007F: "IMDATA", 0x00E5: "MERGEDCELLS",
}
ESCHER_NAMES = {0xF000: "DggContainer", 0xF001: "BStoreContainer",
                0xF002: "DgContainer", 0xF003: "SpgrContainer",
                0xF004: "SpContainer", 0xF00A: "Sp",
                0xF010: "ClientAnchor", 0xF011: "ClientData",
                0xF012: "ClientTextbox"}


def _escher_records(data: bytes, *, depth: int = 0, max_records: int = 100_000):
    if depth > 32:
        raise BiffDrawingError("Escher nesting exceeds safety limit")
    offset = 0
    records = []
    while offset < len(data):
        if len(records) >= max_records:
            raise BiffDrawingError("Escher record count exceeds safety limit")
        if len(data) - offset < 8:
            raise BiffDrawingError("truncated Escher record header")
        ver_inst, rec_type, length = struct.unpack_from("<HHI", data, offset)
        start = offset + 8
        end = start + length
        if end > len(data):
            raise BiffDrawingError("Escher record length exceeds drawing stream")
        payload = data[start:end]
        record = {"type": rec_type, "name": ESCHER_NAMES.get(rec_type, f"0x{rec_type:04X}"),
                  "version": ver_inst & 0xF, "instance": ver_inst >> 4,
                  "length": length, "raw": payload, "children": []}
        if (ver_inst & 0xF) == 0xF:
            try:
                record["children"] = _escher_records(payload, depth=depth + 1,
                                                      max_records=max_records)
            except BiffDrawingError as exc:
                record["parse_error"] = str(exc)
        elif rec_type == 0xF00A and len(payload) >= 8:
            shape_id, flags = struct.unpack_from("<II", payload, 0)
            record["shape_id"] = shape_id
            record["shape_flags"] = flags
        elif rec_type == 0xF010 and len(payload) >= 18:
            flag, c1, dx1, r1, dy1, c2, dx2, r2, dy2 = struct.unpack_from("<9H", payload, 0)
            record["anchor"] = {
                "flags": flag, "from": {"column": c1 + 1, "column_offset": dx1,
                                         "row": r1 + 1, "row_offset": dy1},
                "to": {"column": c2 + 1, "column_offset": dx2,
                       "row": r2 + 1, "row_offset": dy2},
            }
        records.append(record)
        offset = end
    return records


def _walk(records):
    for record in records:
        yield record
        yield from _walk(record.get("children", []))


def _obj_record(payload: bytes, ordinal: int) -> dict[str, Any]:
    offset = 0
    result: dict[str, Any] = {"ordinal": ordinal, "raw": payload,
                              "object_type": None, "object_id": None,
                              "flags": None, "subrecords": []}
    while offset < len(payload):
        if len(payload) - offset < 4:
            result["parse_error"] = "truncated OBJ subrecord header"
            break
        ft, size = struct.unpack_from("<HH", payload, offset)
        offset += 4
        if size > len(payload) - offset:
            result["parse_error"] = "OBJ subrecord exceeds record bounds"
            break
        raw = payload[offset:offset + size]
        offset += size
        sub = {"type": ft, "size": size, "raw": raw}
        if ft == 0x0015 and size >= 6:  # ftCmo
            obj_type, obj_id, flags = struct.unpack_from("<HHH", raw, 0)
            result.update({"object_type": obj_type, "object_id": obj_id,
                           "flags": flags})
            sub.update({"object_type": obj_type, "object_id": obj_id,
                        "flags": flags})
        result["subrecords"].append(sub)
        if ft == 0:
            break
    return result


def parse_biff_drawing_stream(data: bytes, *, max_records: int = 200_000) -> dict[str, Any]:
    """Inventory OBJ/MSODRAWING records from a BIFF workbook stream."""
    data = bytes(data)
    offset = 0
    record_count = 0
    drawings = []
    objects = []
    record_inventory = []
    fragments = []
    while offset < len(data):
        if len(data) - offset < 4:
            raise BiffDrawingError("truncated BIFF record header")
        record_id, length = struct.unpack_from("<HH", data, offset)
        offset += 4
        if length > len(data) - offset:
            raise BiffDrawingError(f"BIFF record 0x{record_id:04X} exceeds stream bounds")
        payload = data[offset:offset + length]
        offset += length
        record_count += 1
        if record_count > max_records:
            raise BiffDrawingError("BIFF record count exceeds safety limit")
        if record_id in BIFF_NAMES:
            record_inventory.append({"record_id": record_id,
                                     "name": BIFF_NAMES[record_id],
                                     "length": length})
        if record_id == 0x005D:
            objects.append(_obj_record(payload, len(objects) + 1))
        elif record_id in (0x00EC, 0x00EB):
            fragments.append(payload)
    drawing_bytes = b"".join(fragments)
    escher = []
    parse_error = None
    if drawing_bytes:
        try:
            escher = _escher_records(drawing_bytes, max_records=max_records)
        except BiffDrawingError as exc:
            parse_error = str(exc)
    flat = list(_walk(escher))
    shapes = [record for record in flat if record.get("shape_id") is not None]
    anchors = [record["anchor"] for record in flat if record.get("anchor")]
    return {
        "record_count": record_count,
        "drawing_record_count": len(fragments),
        "obj_record_count": len(objects),
        "objects": objects,
        "shapes": [{"shape_id": item["shape_id"], "shape_flags": item.get("shape_flags")}
                   for item in shapes],
        "anchors": anchors,
        "escher_records": len(flat),
        "record_inventory": record_inventory,
        "escher_parse_error": parse_error,
        "drawing_raw": drawing_bytes,
    }
