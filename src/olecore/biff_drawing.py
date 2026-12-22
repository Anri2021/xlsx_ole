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
    0x007F: "IMDATA", 0x00E5: "MERGEDCELLS", 0x003C: "CONTINUE",
}
OBJECT_TYPES = {0: "Group", 1: "Line", 2: "Rectangle", 3: "Oval", 4: "Arc", 5: "Chart", 6: "Text", 7: "Button", 8: "Picture", 9: "Polygon", 11: "Checkbox", 12: "RadioButton", 13: "EditBox", 14: "Label", 15: "Dialog", 16: "Spin", 17: "Scrollbar", 18: "List", 19: "GroupBox", 20: "Dropdown", 25: "Note"}
ESCHER_NAMES = {0xF000: "DggContainer", 0xF001: "BStoreContainer",
                0xF002: "DgContainer", 0xF003: "SpgrContainer",
                0xF004: "SpContainer", 0xF00A: "Sp",
                0xF010: "ClientAnchor", 0xF011: "ClientData",
                0xF012: "ClientTextbox"}


def _escher_records(data: bytes, *, depth: int = 0, max_records: int = 100_000, _counter=None):
    if _counter is None:
        _counter = [0]
    if depth > 32:
        raise BiffDrawingError("Escher nesting exceeds safety limit")
    offset = 0
    records = []
    while offset < len(data):
        _counter[0] += 1
        if _counter[0] > max_records:
            raise BiffDrawingError("Escher total record count exceeds safety limit")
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
                                                      max_records=max_records, _counter=_counter)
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
        if ft == 0x0015:  # ftCmo
            if size < 6:
                result["parse_error"] = "ftCmo subrecord is shorter than 6 bytes"
            else:
                obj_type, obj_id, flags = struct.unpack_from("<HHH", raw, 0)
                result.update({
                    "object_type": obj_type,
                    "object_type_name": OBJECT_TYPES.get(obj_type, f"Unknown({obj_type})"),
                    "object_id": obj_id, "flags": flags,
                    "ftcmo_declared_size": size, "ftcmo_size_valid": size == 0x12,
                })
                sub.update({
                    "object_type": obj_type,
                    "object_type_name": OBJECT_TYPES.get(obj_type, f"Unknown({obj_type})"),
                    "object_id": obj_id, "flags": flags,
                })
                if size != 0x12:
                    result.setdefault("warnings", []).append(
                        f"ftCmo size is {size} bytes; specification size is 18"
                    )
        result["subrecords"].append(sub)
        if ft == 0:
            break
    return result


def parse_biff_drawing_stream(data: bytes, *, max_records: int = 200_000) -> dict[str, Any]:
    """Inventory BIFF OBJ/MSODRAWING records and correlate exact shape IDs."""
    if not isinstance(max_records, int) or max_records < 1:
        raise ValueError("max_records must be a positive integer")
    data = bytes(data)
    offset = 0
    record_count = 0
    drawings = []
    objects = []
    record_inventory = []
    fragments = []
    drawing_active = False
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
            drawing_active = False
        elif record_id in (0x00EC, 0x00EB):
            fragments.append(payload)
            drawing_active = True
        elif record_id == 0x003C and drawing_active:
            # BIFF CONTINUE immediately following an MSODRAWING fragment is
            # part of that fragmented Escher stream, not a new record tree.
            fragments.append(payload)
        else:
            drawing_active = False
    drawing_bytes = b"".join(fragments)
    escher = []
    parse_error = None
    if drawing_bytes:
        try:
            escher = _escher_records(drawing_bytes, max_records=max_records)
        except BiffDrawingError as exc:
            parse_error = str(exc)
    flat = list(_walk(escher))
    shapes = []
    for container in (record for record in flat if record.get("type") == 0xF004):
        children = list(_walk(container.get("children", [])))
        sp = next((item for item in children if item.get("type") == 0xF00A), None)
        if sp is not None:
            shapes.append({
                "shape_id": sp.get("shape_id"),
                "shape_flags": sp.get("shape_flags"),
                "anchor": next((item.get("anchor") for item in children if item.get("anchor")), None),
                "client_data_present": any(item.get("type") == 0xF011 for item in children),
            })
    shape_by_id = {str(item["shape_id"]): item for item in shapes if item.get("shape_id") is not None}
    for obj in objects:
        object_id = obj.get("object_id")
        matched = shape_by_id.get(str(object_id)) if object_id is not None else None
        obj["shape_id_match"] = matched is not None
        obj["correlated_shape"] = matched
    anchors = [record["anchor"] for record in shapes if record.get("anchor")]
    escher_errors = [record["parse_error"] for record in flat if record.get("parse_error")]
    return {
        "record_count": record_count,
        "drawing_record_count": len(fragments),
        "obj_record_count": len(objects),
        "objects": objects,
        "shapes": shapes,
        "anchors": anchors,
        "escher_records": len(flat),
        "record_inventory": record_inventory,
        "escher_parse_error": parse_error,
        "escher_parse_errors": escher_errors,
        "drawing_raw": drawing_bytes,
    }
