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
            value = raw.rstrip(b"\x00").decode(encoding)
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
    value = raw.decode("utf-16le", errors="strict").rstrip("\x00") if raw else None
    padding = (-byte_count) % 4
    if padding > len(data) - offset:
        raise OleStructureError("Unicode string padding exceeds stream bounds")
    offset += padding
    return value, offset, chars


def _clipboard_ansi(data: bytes, offset: int, encoding: str | None, *, max_length: int = 0x190) -> tuple[dict[str, Any], int]:
    marker, offset = _u32(data, offset)
    result: dict[str, Any] = {"marker_or_length": marker, "format_id": None, "format_name": None, "raw": b""}
    if marker == 0:
        return result, offset
    if marker in (0xFFFFFFFE, 0xFFFFFFFF):
        value, offset = _u32(data, offset)
        result["format_id"] = value
        return result, offset
    if marker > max_length or marker > len(data) - offset:
        raise OleStructureError("invalid ANSI clipboard-format length")
    raw = data[offset:offset + marker]
    offset += marker
    result["raw"] = raw
    if encoding is not None:
        try:
            result["format_name"] = raw.rstrip(b"\x00").decode(encoding)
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
    end = data.find(b"\x00", offset)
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
        out["declared_size_matches"] = declared_size == len(data) - 4
    return out


def _filetime(value: int) -> str | None:
    if value == 0:
        return None
    from datetime import datetime, timedelta, timezone
    try:
        return (datetime(1601, 1, 1, tzinfo=timezone.utc) + timedelta(microseconds=value // 10)).isoformat()
    except (OverflowError, ValueError):
        return None


def _moniker_record(data: bytes, offset: int, size_including_dword: int, label: str) -> tuple[dict[str, Any] | None, int]:
    if size_including_dword == 0:
        return None, offset
    if size_including_dword < 4:
        raise OleStructureError(f"{label} size is smaller than its DWORD size field")
    payload_size = size_including_dword - 4
    if payload_size > len(data) - offset:
        raise OleStructureError(f"{label} exceeds OLEStream bounds")
    raw = data[offset:offset + payload_size]
    offset += payload_size
    import uuid
    clsid = str(uuid.UUID(bytes_le=raw[:16])) if len(raw) >= 16 else None
    stream_data = raw[16:] if clsid else raw
    from .monikers import parse_moniker
    return {
        "raw": raw, "clsid": clsid, "stream_data": stream_data,
        "decoded": parse_moniker(clsid, stream_data),
    }, offset


def parse_ole_stream(data: bytes) -> dict[str, Any]:
    """Parse the standard OLEStream envelope for embedded and linked objects."""
    if len(data) < 20:
        raise OleStructureError("OLEStream is shorter than its 20-byte base header")
    version, flags, update, reserved, moniker_size = struct.unpack_from("<IIIII", data, 0)
    if version != 0x02000001:
        raise OleStructureError(f"unsupported OLEStream version: 0x{version:08X}")
    if reserved != 0:
        raise OleStructureError("OLEStream Reserved1 must be zero")
    offset = 20
    moniker, offset = _moniker_record(data, offset, moniker_size, "ReservedMonikerStream")
    linked = bool(flags & 0x00000001)
    relative = absolute = None
    clsid = display_name = reserved2 = None
    timestamps = {}

    # MS-OLEDS explicitly forbids all fields after ReservedMonikerStream for
    # embedded objects. Preserve any unexpected bytes without reinterpreting.
    if linked:
        if offset + 4 > len(data):
            raise OleStructureError("linked OLEStream is missing RelativeSourceMonikerStreamSize")
        relative_size, offset = _u32(data, offset)
        relative, offset = _moniker_record(data, offset, relative_size, "RelativeSourceMonikerStream")
        if offset + 4 > len(data):
            raise OleStructureError("linked OLEStream is missing AbsoluteSourceMonikerStreamSize")
        absolute_size, offset = _u32(data, offset)
        if absolute_size == 0:
            raise OleStructureError("linked OLEStream requires an absolute moniker")
        absolute, offset = _moniker_record(data, offset, absolute_size, "AbsoluteSourceMonikerStream")

        # ClsidIndicator is optional. When present it must be -1 and is
        # immediately followed by a 16-byte CLSID packet.
        if offset + 4 <= len(data):
            marker, _ = _u32(data, offset)
            if marker == 0xFFFFFFFF:
                offset += 4
                if offset + 16 > len(data):
                    raise OleStructureError("OLEStream CLSID is truncated")
                import uuid
                clsid = str(uuid.UUID(bytes_le=data[offset:offset + 16]))
                offset += 16

        if offset < len(data):
            display_name, offset, _ = _lp_unicode(data, offset)

        if offset + 4 <= len(data):
            reserved2, offset = _u32(data, offset)
            if len(data) - offset >= 24:
                labels = ("local_update_time", "local_check_update_time", "remote_update_time")
                for label in labels:
                    ticks = struct.unpack_from("<Q", data, offset)[0]
                    offset += 8
                    timestamps[label] = {"filetime": ticks, "iso_utc": _filetime(ticks)}

    return {
        "version": version,
        "flags": flags,
        "is_link": linked,
        "link_update_option": update,
        "reserved1": reserved,
        "reserved_moniker_stream": moniker,
        "relative_source_moniker_stream": relative,
        "absolute_source_moniker_stream": absolute,
        "class_id": clsid,
        "reserved_display_name": display_name,
        "reserved2": reserved2,
        "timestamps": timestamps,
        "trailing_raw": data[offset:],
    }


CLIPBOARD_FORMATS = {
    2: "CF_BITMAP",
    3: "CF_METAFILEPICT",
    8: "CF_DIB",
    14: "CF_ENHMETAFILE",
}




def _parse_target_device(data: bytes, *, ansi_encoding: str | None = None) -> dict[str, Any]:
    """Decode DVTARGETDEVICE offsets without interpreting DEVMODE internals."""
    if len(data) < 12:
        raise OleStructureError("DVTARGETDEVICE is shorter than its 12-byte header")
    size, driver_off, device_off, port_off, devmode_off = struct.unpack_from("<IHHHH", data, 0)
    if size < 12 or size > len(data):
        raise OleStructureError("DVTARGETDEVICE tdSize is outside the supplied bytes")
    result: dict[str, Any] = {
        "td_size": size,
        "driver_name_offset": driver_off,
        "device_name_offset": device_off,
        "port_name_offset": port_off,
        "ext_devmode_offset": devmode_off,
        "raw": data[:size],
        "trailing_raw": data[size:],
    }

    def read_name(label: str, offset: int) -> dict[str, Any] | None:
        if offset == 0:
            return None
        if offset < 12 or offset >= size:
            raise OleStructureError(f"DVTARGETDEVICE {label} offset is outside tdData")
        end = data.find(b"\\x00", offset, size)
        if end < 0:
            raise OleStructureError(f"DVTARGETDEVICE {label} is not NUL terminated")
        raw = data[offset:end]
        value = None
        if ansi_encoding is not None:
            try:
                value = raw.decode(ansi_encoding)
            except (LookupError, UnicodeDecodeError):
                pass
        return {"raw": raw, "value": value, "encoding": ansi_encoding}

    result["driver_name"] = read_name("DriverName", driver_off)
    result["device_name"] = read_name("DeviceName", device_off)
    result["port_name"] = read_name("PortName", port_off)
    if devmode_off:
        if devmode_off < 12 or devmode_off >= size:
            raise OleStructureError("DVTARGETDEVICE ExtDevMode offset is outside tdData")
        result["ext_devmode_raw"] = data[devmode_off:size]
    else:
        result["ext_devmode_raw"] = None
    return result


def parse_ole_presentation(data: bytes, *, ansi_encoding: str | None = None) -> dict[str, Any]:
    """Parse OLEPresentationStream envelope and its optional presentation TOC."""
    clip, offset = _clipboard_ansi(data, 0, ansi_encoding, max_length=0x201)
    if clip.get("marker_or_length") == 0:
        raise OleStructureError("OLE presentation clipboard format cannot be zero")
    target_size, offset = _u32(data, offset)
    if target_size < 4:
        raise OleStructureError("OLE presentation TargetDeviceSize is smaller than 4")
    target_bytes = 0 if target_size == 4 else target_size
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
    if fmt == 2:
        raise OleStructureError("CF_BITMAP is not a valid OLE presentation format")
    aspect_names = {1: "DVASPECT_CONTENT", 2: "DVASPECT_THUMBNAIL",
                    4: "DVASPECT_ICON", 8: "DVASPECT_DOCPRINT"}
    target_info = _parse_target_device(target_device, ansi_encoding=ansi_encoding) if target_device else None
    width_units = {
        8: "MM_HIMETRIC logical units (DIB)",
        3: "MM_ANISOTROPIC logical units (metafile)",
        14: "MM_HIMETRIC logical units (enhanced metafile)",
    }.get(fmt, "format-specific units; raw integer retained")
    result = {
        "clipboard_format": clip,
        "clipboard_format_standard_name": CLIPBOARD_FORMATS.get(fmt),
        "target_device_size": target_size,
        "target_device_raw": target_device,
        "target_device": target_info,
        "aspect": aspect,
        "aspect_name": aspect_names.get(aspect),
        "lindex": lindex,
        "advf": advf,
        "reserved1": reserved,
        "width": width,
        "height": height,
        "width_units": width_units,
        "height_units": width_units,
        "size": size,
        "data": payload,
    }
    # DIB dimensions are taken from the actual bitmap header, separately from
    # the OLE logical extents above. Keep signed source values for diagnostics.
    if fmt == 8:
        try:
            if len(payload) < 4:
                raise OleStructureError("DIB payload is shorter than its header-size field")
            dib_header_size = struct.unpack_from("<I", payload, 0)[0]
            if dib_header_size == 12:
                if len(payload) < 12:
                    raise OleStructureError("BITMAPCOREHEADER is truncated")
                dib_width, dib_height = struct.unpack_from("<HH", payload, 4)
            elif dib_header_size >= 40:
                if dib_header_size > len(payload) or len(payload) < 40:
                    raise OleStructureError("BITMAPINFOHEADER or later DIB header is truncated")
                dib_width, dib_height = struct.unpack_from("<ii", payload, 4)
            else:
                raise OleStructureError(f"unsupported DIB header size: {dib_header_size}")
            result["dib_dimensions"] = {
                "width": abs(dib_width), "height": abs(dib_height),
                "signed_width": dib_width, "signed_height": dib_height,
                "header_size": dib_header_size,
            }
        except OleStructureError as exc:
            result["dib_parse_error"] = str(exc)
    if fmt == 3 and offset < len(data):
        if len(data) - offset < 18:
            raise OleStructureError("OLE presentation Reserved2 must contain 18 bytes")
        result["reserved2"] = data[offset:offset + 18]
        offset += 18
    result["toc_entries"] = []
    if len(data) - offset >= 4:
        toc_signature, next_offset = _u32(data, offset)
        if toc_signature == 0x494E414E:
            toc_count, offset = _u32(data, next_offset)
            if toc_count > 999:
                raise OleStructureError("OLE presentation TOC count exceeds the specification limit")
            entries = []
            for index in range(toc_count):
                toc_clip, offset = _clipboard_ansi(data, offset, ansi_encoding, max_length=0x201)
                device_size, offset = _u32(data, offset)
                if len(data) - offset < 32 + device_size:
                    raise OleStructureError(f"OLE presentation TOC entry {index} exceeds stream bounds")
                aspect2, offset = _u32(data, offset)
                lindex2, offset = _u32(data, offset)
                tymed, offset = _u32(data, offset)
                reserved1 = data[offset:offset + 12]
                offset += 12
                advf2, offset = _u32(data, offset)
                reserved2 = _u32(data, offset)[0]
                offset += 4
                device = data[offset:offset + device_size]
                offset += device_size
                entries.append({
                    "clipboard_format": toc_clip,
                    "target_device_size": device_size,
                    "aspect": aspect2,
                    "lindex": lindex2,
                    "tymed": tymed,
                    "reserved1": reserved1,
                    "advf": advf2,
                    "reserved2": reserved2,
                    "target_device_raw": device,
                })
            result["toc_entries"] = entries
        else:
            result["toc_signature"] = toc_signature
    result["trailing_raw"] = data[offset:]
    return result
