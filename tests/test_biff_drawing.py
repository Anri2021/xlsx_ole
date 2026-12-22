from __future__ import annotations

import struct

from olecore.biff_drawing import parse_biff_drawing_stream


def _biff_record(record_id, payload):
    return struct.pack("<HH", record_id, len(payload)) + payload


def test_biff_drawing_extracts_obj_shape_id_and_anchor():
    cmo = struct.pack("<HHH", 8, 42, 0)
    obj_payload = struct.pack("<HH", 0x0015, len(cmo)) + cmo + struct.pack("<HH", 0, 0)

    shape = struct.pack("<HHI", 0x0002, 0xF00A, 8) + struct.pack("<II", 1025, 0)
    anchor_values = (0, 2, 100, 4, 200, 5, 300, 7, 400)
    anchor = struct.pack("<HHI", 0x0000, 0xF010, 18) + struct.pack("<9H", *anchor_values)
    container_payload = shape + anchor
    drawing = struct.pack("<HHI", 0x000F, 0xF004, len(container_payload)) + container_payload

    workbook_stream = (
        _biff_record(0x005D, obj_payload)
        + _biff_record(0x00EC, drawing)
    )
    result = parse_biff_drawing_stream(workbook_stream)

    assert result["obj_record_count"] == 1
    assert result["objects"][0]["object_type"] == 8
    assert result["objects"][0]["object_id"] == 42
    assert result["shapes"][0]["shape_id"] == 1025
    assert result["anchors"][0]["from"] == {
        "column": 3, "column_offset": 100, "row": 5, "row_offset": 200
    }
    assert result["anchors"][0]["to"] == {
        "column": 6, "column_offset": 300, "row": 8, "row_offset": 400
    }


def test_biff_drawing_rejects_truncated_record():
    result = None
    try:
        parse_biff_drawing_stream(b"\xEC\x00\x04\x00x")
    except ValueError as exc:
        result = str(exc)
    assert result and "bounds" in result
