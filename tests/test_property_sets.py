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
