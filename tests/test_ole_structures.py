from __future__ import annotations

import struct

import pytest

from olecore.ole_structures import (
    OleStructureError,
    parse_comp_obj,
    parse_ole10native,
    parse_ole_presentation,
    parse_ole_stream,
)


def _lp_unicode(value: str) -> bytes:
    raw = (value + "\x00").encode("utf-16le")
    return struct.pack("<I", len(raw) // 2) + raw + (b"\x00" * ((-len(raw)) % 4))


def _native(payload: bytes, *, package: bool = False) -> bytes:
    body = (
        struct.pack("<H", 2)
        + b"file.bin\x00"
        + b"source\x00"
        + struct.pack("<II", 0, 0)
        + b"temp\x00"
        + struct.pack("<I", len(payload))
        + payload
    )
    return body if package else struct.pack("<I", len(body)) + body


def test_compobj_reads_ansi_without_guessing_code_page():
    raw = b"\x00" * 28 + struct.pack("<I", 6) + b"Excel\x00" + struct.pack("<I", 0)
    result = parse_comp_obj(raw)
    assert result["ansi_user_type_raw"] == b"Excel\x00"
    assert result["ansi_user_type"] is None
    assert result["unicode_user_type"] is None


def test_compobj_reads_unicode_extension():
    raw = (
        b"\x00" * 28
        + struct.pack("<I", 1) + b"\x00"
        + struct.pack("<I", 0)
        + struct.pack("<I", 1) + b"\x00"
        + struct.pack("<I", 0x71B239F4)
        + _lp_unicode("Excel Worksheet")
        + struct.pack("<I", 0)
        + _lp_unicode("")
    )
    result = parse_comp_obj(raw)
    assert result["unicode_user_type"] == "Excel Worksheet"


def test_ole10native_extracts_native_payload_and_declared_size():
    payload = b"%PDF-1.7 test"
    result = parse_ole10native(_native(payload))
    assert result["payload"] == payload
    assert result["declared_size_matches"] is True
    assert result["filename"] is None


def test_ole10native_package_variant():
    payload = b"PK\x03\x04zip data"
    result = parse_ole10native(_native(payload, package=True), package=True)
    assert result["payload"] == payload
    assert result["is_package_variant"] is True


def test_ole_stream_reads_embedded_base_structure():
    data = struct.pack("<IIIII", 0x02000001, 0, 0, 0, 0)
    result = parse_ole_stream(data)
    assert result["is_link"] is False
    assert result["reserved_moniker_stream"] is None
    assert result["trailing_raw"] == b""


def test_ole_stream_reads_link_monikers_clsid_and_filetimes():
    import uuid

    moniker_clsid = uuid.UUID("00000303-0000-0000-C000-000000000046")
    object_clsid = uuid.UUID("00020820-0000-0000-C000-000000000046")
    relative = moniker_clsid.bytes_le + b"relative"
    absolute = moniker_clsid.bytes_le + b"absolute"
    data = (
        struct.pack("<IIIII", 0x02000001, 1, 1, 0, 0)
        + struct.pack("<I", len(relative) + 4) + relative
        + struct.pack("<I", len(absolute) + 4) + absolute
        + struct.pack("<I", 0xFFFFFFFF) + object_clsid.bytes_le
        + _lp_unicode("")
        + struct.pack("<I", 0xFFFFFFFF)
        + b"\x00" * 24
    )
    result = parse_ole_stream(data)
    assert result["is_link"] is True
    assert result["class_id"] == str(object_clsid)
    assert result["relative_source_moniker_stream"]["clsid"] == str(moniker_clsid)
    assert result["absolute_source_moniker_stream"]["stream_data"] == b"absolute"
    assert result["absolute_source_moniker_stream"]["decoded"]["kind"] == "FileMoniker"
    assert set(result["timestamps"]) == {
        "local_update_time", "local_check_update_time", "remote_update_time"
    }


def test_ole_presentation_reads_payload_and_standard_clipboard_format():
    data = (
        struct.pack("<II", 0xFFFFFFFE, 8)  # CF_DIB
        + struct.pack("<I", 4)             # No target device
        + struct.pack("<IIIIII", 1, 0xFFFFFFFF, 2, 0, 100, 50)
        + struct.pack("<I", 4) + b"DIB!"
    )
    result = parse_ole_presentation(data)
    assert result["clipboard_format_standard_name"] == "CF_DIB"
    assert result["aspect_name"] == "DVASPECT_CONTENT"
    assert result["width_units"] == "MM_HIMETRIC logical units (DIB)"
    assert "dib_parse_error" in result
    assert result["data"] == b"DIB!"
    assert result["trailing_raw"] == b""



def test_ole_presentation_parses_unaligned_toc_entries():
    data = (
        struct.pack("<II", 0xFFFFFFFE, 8)
        + struct.pack("<I", 4)
        + struct.pack("<IIIIII", 1, 0xFFFFFFFF, 2, 0, 100, 50)
        + struct.pack("<I", 1) + b"D"
        + struct.pack("<II", 0x494E414E, 1)
        + struct.pack("<II", 0xFFFFFFFE, 3)
        + struct.pack("<IIII", 0, 1, 0xFFFFFFFF, 32)
        + b"R" * 12
        + struct.pack("<II", 2, 24)
    )
    result = parse_ole_presentation(data)
    assert result["data"] == b"D"
    assert len(result["toc_entries"]) == 1
    assert result["toc_entries"][0]["clipboard_format"]["format_id"] == 3
    assert result["toc_entries"][0]["tymed"] == 32
    assert result["toc_entries"][0]["target_device_raw"] == b""


def test_ole_presentation_rejects_cf_bitmap():
    data = (
        struct.pack("<II", 0xFFFFFFFE, 2)
        + struct.pack("<I", 4)
        + struct.pack("<IIIIII", 1, 0xFFFFFFFF, 2, 0, 10, 10)
        + struct.pack("<I", 0)
    )
    with pytest.raises(OleStructureError, match="CF_BITMAP"):
        parse_ole_presentation(data)




def test_ole_presentation_parses_target_device_and_dib_header_dimensions():
    target = struct.pack("<IHHHH", 16, 12, 0, 0, 0) + b"Drv\x00"
    dib = (
        struct.pack("<IiiHHIIiiII", 40, 640, -480, 1, 24, 0, 0, 0, 0, 0, 0)
    )
    data = (
        struct.pack("<II", 0xFFFFFFFE, 8)
        + struct.pack("<I", len(target)) + target
        + struct.pack("<IIIIII", 1, 0xFFFFFFFF, 2, 0, 6400, 4800)
        + struct.pack("<I", len(dib)) + dib
    )
    result = parse_ole_presentation(data, ansi_encoding="cp1252")
    assert result["target_device"]["td_size"] == len(target)
    assert result["target_device"]["driver_name"]["value"] == "Drv"
    assert result["target_device"]["device_name"] is None
    assert result["dib_dimensions"]["width"] == 640
    assert result["dib_dimensions"]["height"] == 480
    assert result["width"] == 6400
    assert result["width_units"] == "MM_HIMETRIC logical units (DIB)"


def test_ole_presentation_rejects_invalid_target_device_offsets():
    target = struct.pack("<IHHHH", 12, 11, 0, 0, 0)
    data = (
        struct.pack("<II", 0xFFFFFFFE, 8)
        + struct.pack("<I", len(target)) + target
        + struct.pack("<IIIIII", 1, 0xFFFFFFFF, 2, 0, 10, 10)
        + struct.pack("<I", 0)
    )
    with pytest.raises(OleStructureError, match="offset"):
        parse_ole_presentation(data)

def test_embedded_ole_stream_does_not_decode_link_only_fields():
    data = struct.pack("<IIIII", 0x02000001, 0, 0, 0, 0) + b"extra"
    result = parse_ole_stream(data)
    assert result["is_link"] is False
    assert result["class_id"] is None
    assert result["trailing_raw"] == b"extra"


@pytest.mark.parametrize(
    "parser,data",
    [
        (parse_comp_obj, b"short"),
        (parse_ole10native, b"\x00"),
        (parse_ole_stream, b"\x00" * 19),
        (parse_ole_presentation, b"\x00" * 8),
    ],
)
def test_truncated_structures_fail_safely(parser, data):
    with pytest.raises(OleStructureError):
        parser(data)


def test_ole_presentation_reports_metafile_units_without_claiming_himetric():
    data = (
        struct.pack("<II", 0xFFFFFFFE, 3)
        + struct.pack("<I", 4)
        + struct.pack("<IIIIII", 1, 0xFFFFFFFF, 2, 0, 100, 50)
        + struct.pack("<I", 0) + b"\x00" * 18
    )
    result = parse_ole_presentation(data)
    assert result["width"] == 100
    assert result["width_units"] == "MM_ANISOTROPIC logical units (metafile)"
    assert "width_cm" not in result
