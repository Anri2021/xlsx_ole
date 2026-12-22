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


def test_biff_drawing_correlates_obj_cmo_id_with_escher_shape_id():
    cmo = struct.pack("<HHH", 8, 42, 0) + b"\x00" * 12
    obj_payload = struct.pack("<HH", 0x0015, len(cmo)) + cmo + struct.pack("<HH", 0, 0)
    shape = struct.pack("<HHI", 0x0002, 0xF00A, 8) + struct.pack("<II", 42, 0)
    anchor_values = (0, 1, 0, 2, 0, 3, 0, 4, 0)
    anchor = struct.pack("<HHI", 0x0000, 0xF010, 18) + struct.pack("<9H", *anchor_values)
    container = struct.pack("<HHI", 0x000F, 0xF004, len(shape + anchor)) + shape + anchor
    stream = _biff_record(0x005D, obj_payload) + _biff_record(0x00EC, container)

    result = parse_biff_drawing_stream(stream)
    obj = result["objects"][0]
    assert obj["object_type_name"] == "Picture"
    assert obj["ftcmo_size_valid"] is True
    assert obj["shape_id_match"] is True
    assert obj["correlated_shape"]["shape_id"] == 42


def test_biff_drawing_global_escher_record_limit_is_shared_across_nested_containers():
    shape = struct.pack("<HHI", 0x0002, 0xF00A, 8) + struct.pack("<II", 42, 0)
    nested = struct.pack("<HHI", 0x000F, 0xF004, len(shape)) + shape
    outer = struct.pack("<HHI", 0x000F, 0xF000, len(nested)) + nested
    stream = _biff_record(0x00EC, outer)
    result = parse_biff_drawing_stream(stream, max_records=2)
    def walk(records):
        for record in records:
            yield record
            yield from walk(record.get("children", []))
    assert result["escher_parse_errors"]
    assert "total record count" in result["escher_parse_errors"][0]


def test_biff_drawing_reassembles_immediate_continue_fragment():
    shape = struct.pack("<HHI", 0x0002, 0xF00A, 8) + struct.pack("<II", 42, 0)
    container = struct.pack("<HHI", 0x000F, 0xF004, len(shape)) + shape
    split_at = 9
    stream = (
        _biff_record(0x00EC, container[:split_at])
        + _biff_record(0x003C, container[split_at:])
    )
    result = parse_biff_drawing_stream(stream)
    assert result["escher_parse_error"] is None
    assert result["shapes"][0]["shape_id"] == 42
    assert result["record_inventory"][-1]["name"] == "CONTINUE"
