"""Bounded parsers for the public OLE data structures in MS-OLEDS.

The compound-file container itself is delegated to olefile.  These helpers only
interpret structures whose byte layouts are specified by Microsoft; private
application streams are deliberately left opaque.
"""
from __future__ import annotations

import struct
from typing import Any


class OleStructureError(ValueError):
    """A truncated or structurally invalid OLE stream."""


def _u32(data: bytes, offset: int) -> tuple[int, int]:
    if offset < 0 or offset + 4 > len(data):
        raise OleStructureError("unexpected end of OLE stream while reading DWORD")
    return struct.unpack_from("<I", data, offset)[0], offset + 4


def _u16(data: bytes, offset: int) -> tuple[int, int]:
    if offset < 0 or offset + 2 > len(data):
        raise OleStructureError("unexpected end of OLE stream while reading WORD")
    return struct.unpack_from("<H", data, offset)[0], offset + 2


def _lp_ansi(data: bytes, offset: int, encoding: str | None) -> tuple[bytes, str | None, int, int]:
    length, offset = _u32(data, offset)
    if length > len(data) - offset:
        raise OleStructureError("length-prefixed ANSI string exceeds stream bounds")
    raw = data[offset:offset + length]
    offset += length
    value = None
    if encoding is not None:
        try:
            value = raw.rstrip(b"\\x00").decode(encoding)
        except (LookupError, UnicodeDecodeError):
            value = None
    return raw, value, offset, length


def _lp_unicode(data: bytes, offset: int) -> tuple[str | None, int, int]:
    chars, offset = _u32(data, offset)
    byte_count = chars * 2
    if byte_count > len(data) - offset:
        raise OleStructureError("length-prefixed Unicode string exceeds stream bounds")
    raw = data[offset:offset + byte_count]
    offset += byte_count
    # MS-OLEDS length is in UTF-16 code units and includes the terminating NUL.
    value = raw.decode("utf-16le", errors="strict").rstrip("\\x00") if raw else None
    padding = (-byte_count) % 4
    if padding > len(data) - offset:
        raise OleStructureError("Unicode string padding exceeds stream bounds")
    offset += padding
    return value, offset, chars


def _clipboard_ansi(data: bytes, offset: int, encoding: str | None) -> tuple[dict[str, Any], int]:
    marker, offset = _u32(data, offset)
    result: dict[str, Any] = {"marker_or_length": marker, "format_id": None, "format_name": None, "raw": b""}
    if marker == 0:
        return result, offset
    if marker in (0xFFFFFFFE, 0xFFFFFFFF):
        value, offset = _u32(data, offset)
        result["format_id"] = value
        return result, offset
    if marker > 0x190 or marker > len(data) - offset:
        raise OleStructureError("invalid ANSI clipboard-format length")
    raw = data[offset:offset + marker]
    offset += marker
    result["raw"] = raw
    if encoding is not None:
        try:
            result["format_name"] = raw.rstrip(b"\\x00").decode(encoding)
        except (LookupError, UnicodeDecodeError):
            pass
    return result, offset


def _clipboard_unicode(data: bytes, offset: int) -> tuple[dict[str, Any], int]:
    marker, offset = _u32(data, offset)
    result: dict[str, Any] = {"marker_or_length": marker, "format_id": None, "format_name": None}
    if marker == 0:
        return result, offset
    if marker in (0xFFFFFFFE, 0xFFFFFFFF):
        value, offset = _u32(data, offset)
        result["format_id"] = value
        return result, offset
    if marker > 0x190:
        raise OleStructureError("invalid Unicode clipboard-format length")
    name, offset, _ = _lp_unicode(data, offset - 4)  # marker is the length field
    result["format_name"] = name
    return result, offset


def parse_comp_obj(data: bytes, *, ansi_encoding: str | None = None) -> dict[str, Any]:
    """Parse a \x01CompObj stream (MS-OLEDS 2.3.7-2.3.8)."""
    if len(data) < 28:
        raise OleStructureError("CompObj stream is shorter than its 28-byte header")
    out: dict[str, Any] = {
        "header": data[:28],
        "ansi_user_type_raw": b"",
        "ansi_user_type": None,
        "ansi_clipboard_format": None,
        "unicode_user_type": None,
        "unicode_clipboard_format": None,
    }
    offset = 28
    raw, value, offset, _ = _lp_ansi(data, offset, ansi_encoding)
    out["ansi_user_type_raw"] = raw
    out["ansi_user_type"] = value
    clip, offset = _clipboard_ansi(data, offset, ansi_encoding)
    out["ansi_clipboard_format"] = clip

    # Reserved1 controls whether the Unicode extension is present.
    if offset >= len(data):
        return out
    reserved_raw, _, offset, reserved_length = _lp_ansi(data, offset, ansi_encoding)
    out["reserved1_raw"] = reserved_raw
    if reserved_length == 0 or reserved_length > 0x28 or offset >= len(data):
        return out

    marker, offset = _u32(data, offset)
    out["unicode_marker"] = marker
    if marker != 0x71B239F4:
        out["trailing_raw"] = data[offset:]
        return out

    unicode_name, offset, _ = _lp_unicode(data, offset)
    out["unicode_user_type"] = unicode_name
    unicode_clip, offset = _clipboard_unicode(data, offset)
    out["unicode_clipboard_format"] = unicode_clip
    if offset < len(data):
        try:
            reserved2, offset, _ = _lp_unicode(data, offset)
            out["reserved2"] = reserved2
        except OleStructureError:
            out["trailing_raw"] = data[offset:]
    return out


def _cstring(data: bytes, offset: int) -> tuple[bytes, int]:
    end = data.find(b"\\x00", offset)
    if end < 0:
        raise OleStructureError("unterminated OLE native string")
    return data[offset:end], end + 1


def _decode_ansi(raw: bytes, encoding: str | None) -> str | None:
    if encoding is None:
        return None
    try:
        return raw.decode(encoding)
    except (LookupError, UnicodeDecodeError):
        return None


def parse_ole10native(
    data: bytes, *, ansi_encoding: str | None = None, package: bool = False
) -> dict[str, Any]:
    """Parse an Ole10Native/Package native-data stream with strict bounds checks.

    ANSI byte strings remain available in *_raw fields.  They are decoded only
    when the caller explicitly supplies an encoding.
    """
    offset = 0
    declared_size = None
    if not package:
        declared_size, offset = _u32(data, offset)
    flags, offset = _u16(data, offset)
    filename, offset = _cstring(data, offset)
    source_path, offset = _cstring(data, offset)
    unknown1, offset = _u32(data, offset)
    unknown2, offset = _u32(data, offset)
    temp_path, offset = _cstring(data, offset)
    actual_size, offset = _u32(data, offset)
    if actual_size > len(data) - offset:
        raise OleStructureError("Ole10Native payload length exceeds stream bounds")
    payload = data[offset:offset + actual_size]
    trailing = data[offset + actual_size:]
    out = {
        "declared_size": declared_size,
        "flags": flags,
        "filename_raw": filename,
        "source_path_raw": source_path,
        "temp_path_raw": temp_path,
        "filename": _decode_ansi(filename, ansi_encoding),
        "source_path": _decode_ansi(source_path, ansi_encoding),
        "temp_path": _decode_ansi(temp_path, ansi_encoding),
        "unknown1": unknown1,
        "unknown2": unknown2,
        "actual_size": actual_size,
        "payload": payload,
        "trailing_raw": trailing,
        "is_link": bool(flags & 0x0001),
        "is_package_variant": package,
    }
    if declared_size is not None:
        out["declared_size_matches"] = declared_size in (actual_size, len(data) - 4)
    return out


def parse_ole_stream(data: bytes) -> dict[str, Any]:
    """Parse the fixed OLEStream header and retain its variable moniker tail.

    MonikerStream payloads are vendor/moniker-specific binary formats.  Their
    bytes are retained exactly instead of being guessed or interpreted as a
    filesystem path.
    """
    if len(data) < 20:
        raise OleStructureError("OLEStream is shorter than its 20-byte base header")
    version, flags, update, reserved, moniker_size = struct.unpack_from("<IIIII", data, 0)
    if moniker_size > len(data) - 20:
        raise OleStructureError("ReservedMonikerStreamSize exceeds stream bounds")
    moniker = data[20:20 + moniker_size]
    return {
        "version": version,
        "flags": flags,
        "is_link": bool(flags & 0x00000001),
        "link_update_option": update,
        "reserved": reserved,
        "reserved_moniker_stream_size": moniker_size,
        "reserved_moniker_stream": moniker,
        "trailing_raw": data[20 + moniker_size:],
    }


CLIPBOARD_FORMATS = {
    2: "CF_BITMAP",
    3: "CF_METAFILEPICT",
    8: "CF_DIB",
    14: "CF_ENHMETAFILE",
}


def parse_ole_presentation(data: bytes, *, ansi_encoding: str | None = None) -> dict[str, Any]:
    """Parse the common OLEPresentationStream envelope (MS-OLEDS 2.3.4)."""
    clip, offset = _clipboard_ansi(data, 0, ansi_encoding)
    target_size, offset = _u32(data, offset)
    if target_size < 4:
        raise OleStructureError("OLE presentation TargetDeviceSize is smaller than 4")
    target_bytes = target_size - 4
    if target_bytes > len(data) - offset:
        raise OleStructureError("OLE presentation target device exceeds stream bounds")
    target_device = data[offset:offset + target_bytes]
    offset += target_bytes
    values = []
    for _ in range(6):
        value, offset = _u32(data, offset)
        values.append(value)
    aspect, lindex, advf, reserved, width, height = values
    size, offset = _u32(data, offset)
    if size > len(data) - offset:
        raise OleStructureError("OLE presentation data length exceeds stream bounds")
    payload = data[offset:offset + size]
    offset += size
    fmt = clip.get("format_id")
    return {
        "clipboard_format": clip,
        "clipboard_format_standard_name": CLIPBOARD_FORMATS.get(fmt),
        "target_device_size": target_size,
        "target_device_raw": target_device,
        "aspect": aspect,
        "lindex": lindex,
        "advf": advf,
        "reserved": reserved,
        "width": width,
        "height": height,
        "size": size,
        "data": payload,
        "trailing_raw": data[offset:],
    }
