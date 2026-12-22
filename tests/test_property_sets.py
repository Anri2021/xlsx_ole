from __future__ import annotations

import struct
import uuid

import pytest

from olecore.property_sets import (
    PropertySetError,
    SUMMARY_INFORMATION,
    parse_property_set_stream,
)


def _summary_stream():
    # PID 1 = VT_I2 CodePage(1252), PID 2 = VT_LPSTR "Demo".
    codepage = struct.pack("<HHh", 2, 0, 1252) + b"\x00\x00"
    title = struct.pack("<HHI", 30, 0, 5) + b"Demo\x00" + b"\x00" * 3
    section = (
        struct.pack("<II", 48, 2)
        + struct.pack("<II", 1, 24)
        + struct.pack("<II", 2, 32)
        + codepage + title
    )
    header = (
        struct.pack("<HHI", 0xFFFE, 0, 0)
        + b"\x00" * 16
        + struct.pack("<I", 1)
        + uuid.UUID(SUMMARY_INFORMATION).bytes_le
        + struct.pack("<I", 48)
    )
    return header + section


def test_summary_information_decodes_codepage_and_lpstr():
    result = parse_property_set_stream(_summary_stream())
    section = result["sections"][0]
    assert section["fmtid"] == SUMMARY_INFORMATION
    assert section["codepage"] == 1252
    assert section["properties"][2]["name"] == "Title"
    assert section["properties"][2]["value"] == "Demo"
    assert section["properties"][2]["typed_value"]["vartype_name"] == "LPSTR"


@pytest.mark.parametrize("raw", [b"", b"\x00" * 27, b"\x00" * 28])
def test_property_set_rejects_truncated_or_invalid_header(raw):
    with pytest.raises(PropertySetError):
        parse_property_set_stream(raw)


def test_property_set_rejects_section_offset_outside_stream():
    raw = (
        struct.pack("<HHI", 0xFFFE, 0, 0) + b"\x00" * 16
        + struct.pack("<I", 1)
        + uuid.UUID(SUMMARY_INFORMATION).bytes_le
        + struct.pack("<I", 0x1000)
    )
    with pytest.raises(PropertySetError, match="section offset"):
        parse_property_set_stream(raw)


def _property_set(items, *, fmtid=SUMMARY_INFORMATION):
    """Build a one-section property-set stream; items are (PID, complete value packet)."""
    table_length = 8 + len(items) * 8
    cursor = (table_length + 3) & ~3
    offsets = []
    payload = bytearray()
    for pid, packet in items:
        offsets.append((pid, cursor))
        payload.extend(packet)
        padding = (-len(packet)) % 4
        payload.extend(b"\x00" * padding)
        cursor += len(packet) + padding
    section_size = 8 + table_length - 8 + len(payload)
    section = bytearray(struct.pack("<II", section_size, len(items)))
    for pid, offset in offsets:
        section.extend(struct.pack("<II", pid, offset))
    section.extend(payload)
    stream = (
        struct.pack("<HHI", 0xFFFE, 0, 0) + b"\x00" * 16
        + struct.pack("<I", 1) + uuid.UUID(fmtid).bytes_le
        + struct.pack("<I", 48) + section
    )
    # The section begins at byte 48 after the 28-byte stream header and 20-byte descriptor.
    return bytes(stream)


def _codepage_packet(value):
    return struct.pack("<HHhH", 2, 0, value, 0)


def test_ansi_dictionary_entry_is_not_individually_padded():
    dictionary = (
        struct.pack("<I", 1) + struct.pack("<II", 2, 6) + b"Title\x00"
        + b"\x00\x00"  # Dictionary packet padding after its final entry.
    )
    title = struct.pack("<HHI", 30, 0, 5) + b"Demo\x00" + b"\x00" * 3
    parsed = parse_property_set_stream(_property_set([
        (0, dictionary), (1, _codepage_packet(1252)), (2, title),
    ]))
    section = parsed["sections"][0]
    assert section["dictionary"][2] == "Title"
    assert section["properties"][2]["name"] == "Title"
    assert section["properties"][2]["value"] == "Demo"


def test_unicode_dictionary_and_lpwstr_decode_utf16_with_code_unit_lengths():
    name = "Title\x00".encode("utf-16le")
    dictionary = struct.pack("<I", 1) + struct.pack("<II", 2, 6) + name
    value = "Demo\x00".encode("utf-16le")
    title = struct.pack("<HHI", 31, 0, 5) + value
    parsed = parse_property_set_stream(_property_set([
        (0, dictionary), (1, _codepage_packet(1200)), (2, title),
    ]))
    section = parsed["sections"][0]
    assert section["dictionary"][2] == "Title"
    assert section["properties"][2]["value"] == "Demo"


def test_property_vectors_align_after_the_complete_packed_array():
    vector = struct.pack("<HHI", 0x1002, 0, 3) + struct.pack("<3h", 10, 20, 30) + b"\x00\x00"
    parsed = parse_property_set_stream(_property_set([
        (1, _codepage_packet(1252)), (2, vector),
    ]))
    typed = parsed["sections"][0]["properties"][2]
    assert typed["value"] == [10, 20, 30]
    assert typed["typed_value"]["vector"] is True
    assert typed["typed_value"]["padding"] == b"\x00\x00"


def test_property_set_enforces_default_stream_size_limit_and_supports_opt_out():
    small = _summary_stream()
    with pytest.raises(PropertySetError, match="configured limit"):
        parse_property_set_stream(small + b"\x00" * 2048, max_size=len(small))
    expanded = parse_property_set_stream(small + b"\x00" * 2048, max_size=None)
    assert expanded["section_count"] == 1
    assert expanded["trailing_raw"] == b"\x00" * 2048
    assert expanded["unclaimed_ranges"][-1]["raw"] == b"\x00" * 2048


def test_property_set_clipboard_data_packet_retains_format_and_bytes():
    data = b"clipdata"
    clipboard = struct.pack("<HHII", 71, 0, len(data) + 4, 8) + data
    parsed = parse_property_set_stream(_property_set([
        (1, _codepage_packet(1252)), (2, clipboard),
    ]))
    prop = parsed["sections"][0]["properties"][2]
    assert prop["value"] == data
    assert prop["typed_value"]["clipboard_format"] == 8



def test_scalar_vt_variant_recursively_decodes_nested_typed_property_value():
    inner = struct.pack("<HHI", 30, 0, 5) + b"Demo\x00" + b"\x00" * 3
    outer = struct.pack("<HH", 12, 0) + inner
    parsed = parse_property_set_stream(_property_set([
        (1, _codepage_packet(1252)), (2, outer),
    ]))
    prop = parsed["sections"][0]["properties"][2]
    assert prop["value"] == "Demo"
    assert prop["typed_value"]["nested_variant"] is True


def test_property_set_rejects_nonzero_typed_property_padding():
    malformed = struct.pack("<HHI", 30, 1, 5) + b"Demo\x00" + b"\x00" * 3
    parsed = parse_property_set_stream(_property_set([
        (1, _codepage_packet(1252)), (2, malformed),
    ]))
    prop = parsed["sections"][0]["properties"][2]
    assert prop["value"] is None
    assert "MUST be zero" in prop["typed_value"]["parse_error"]
