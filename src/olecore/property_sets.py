"""Bounded reader for OLE Property Set streams (MS-OLEPS).

Raw bytes are retained for every property. Common scalar and vector types are
decoded without executing COM or following indirect stream/storage references.
Unknown and unsupported types remain opaque.
"""
from __future__ import annotations

import struct
import uuid
from datetime import datetime, timedelta, timezone
from decimal import Decimal
from typing import Any


class PropertySetError(ValueError):
    """A malformed, truncated, or over-limit OLE property-set stream."""


SUMMARY_INFORMATION = "F29F85E0-4FF9-1068-AB91-08002B27B3D9"
DOCUMENT_SUMMARY_INFORMATION = "D5CDD502-2E9C-101B-9397-08002B2CF9AE"
USER_DEFINED_PROPERTIES = "D5CDD505-2E9C-101B-9397-08002B2CF9AE"

SUMMARY_PROPERTY_NAMES = {
    1: "CodePage", 2: "Title", 3: "Subject", 4: "Author",
    5: "Keywords", 6: "Comments", 7: "Template", 8: "LastSavedBy",
    9: "RevisionNumber", 10: "TotalEditingTime", 11: "LastPrinted",
    12: "CreateTime", 13: "LastSaveTime", 14: "PageCount",
    15: "WordCount", 16: "CharacterCount", 17: "Thumbnail",
    18: "ApplicationName", 19: "Security",
}
DOCUMENT_SUMMARY_PROPERTY_NAMES = {
    1: "CodePage", 2: "Category", 3: "PresentationFormat",
    4: "ByteCount", 5: "LineCount", 6: "ParagraphCount",
    7: "SlideCount", 8: "NoteCount", 9: "HiddenSlideCount",
    10: "MMClipCount", 11: "Scale", 12: "HeadingPairs",
    13: "TitlesOfParts", 14: "Manager", 15: "Company",
    16: "LinksUpToDate", 17: "CharacterCountWithSpaces",
    19: "SharedDocument", 20: "LinkBase", 21: "HLinks",
    22: "HyperlinksChanged", 23: "AppVersion", 24: "ContentType",
    25: "ContentStatus", 26: "Language", 27: "DocumentVersion",
}
_VT_NAMES = {
    0: "EMPTY", 1: "NULL", 2: "I2", 3: "I4", 4: "R4", 5: "R8", 12: "VARIANT",
    6: "CY", 7: "DATE", 8: "BSTR", 10: "ERROR", 11: "BOOL",
    14: "DECIMAL", 16: "I1", 17: "UI1", 18: "UI2", 19: "UI4",
    20: "I8", 21: "UI8", 22: "INT", 23: "UINT", 30: "LPSTR",
    31: "LPWSTR", 64: "FILETIME", 65: "BLOB", 66: "STREAM",
    67: "STORAGE", 68: "STREAMED_OBJECT", 69: "STORED_OBJECT",
    70: "BLOB_OBJECT", 71: "CF", 72: "CLSID", 73: "VERSIONED_STREAM",
}
_CP_MAP = {
    0: "cp1252", 874: "cp874", 932: "cp932", 936: "gbk",
    949: "cp949", 950: "cp950", 1200: "utf-16le", 1250: "cp1250",
    1251: "cp1251", 1252: "cp1252", 1253: "cp1253",
    1254: "cp1254", 1255: "cp1255", 1256: "cp1256",
    1257: "cp1257", 1258: "cp1258", 65001: "utf-8",
}
_MAX_PROPERTY_COUNT = 100_000
_MAX_VECTOR_COUNT = 100_000
_MAX_VALUE_BYTES = 64 * 1024 * 1024
_DEFAULT_MAX_STREAM_SIZE = 2 * 1024 * 1024


def _need(data: bytes, offset: int, size: int, end: int, what: str) -> None:
    if offset < 0 or size < 0 or end < 0 or end > len(data) or offset + size > end:
        raise PropertySetError(f"{what} exceeds property-set bounds")


def _align4(value: int) -> int:
    return (value + 3) & ~3


def _read_u32(data: bytes, offset: int, end: int, what: str = "DWORD") -> tuple[int, int]:
    _need(data, offset, 4, end, what)
    return struct.unpack_from("<I", data, offset)[0], offset + 4


def _codec(codepage: int) -> str:
    return _CP_MAP.get(codepage, f"cp{codepage}")


def _decode(raw: bytes, encoding: str) -> tuple[str | None, str | None]:
    try:
        return raw.decode(encoding, errors="strict").rstrip("\x00"), None
    except (LookupError, UnicodeDecodeError):
        return None, encoding


def _filetime(value: int) -> str | None:
    if not value:
        return None
    try:
        return (datetime(1601, 1, 1, tzinfo=timezone.utc)
                + timedelta(microseconds=value // 10)).isoformat()
    except (OverflowError, ValueError):
        return None


def _read_codepage_string(
    data: bytes, offset: int, end: int, codepage: int
) -> tuple[str | None, dict[str, Any], int]:
    length, offset = _read_u32(data, offset, end, "CodePageString length")
    if length > _MAX_VALUE_BYTES:
        raise PropertySetError("CodePageString exceeds 64 MiB safety limit")
    if codepage == 1200 and length % 2:
        raise PropertySetError("Unicode CodePageString byte length must be even")
    padded_length = _align4(length)
    _need(data, offset, padded_length, end, "CodePageString bytes/padding")
    raw = data[offset:offset + length]
    padding = data[offset + length:offset + padded_length]
    codec = _codec(codepage)
    value, decode_error = _decode(raw, codec)
    info = {
        "raw_value": raw,
        "length_field": length,
        "encoding": codec,
        "padding": padding,
        "padding_nonzero": any(padding),
    }
    if decode_error:
        info["decode_error"] = decode_error
    return value, info, offset + padded_length


def _read_unicode_string(
    data: bytes, offset: int, end: int
) -> tuple[str | None, dict[str, Any], int]:
    char_count, offset = _read_u32(data, offset, end, "UnicodeString character count")
    byte_count = char_count * 2
    if byte_count > _MAX_VALUE_BYTES:
        raise PropertySetError("UnicodeString exceeds 64 MiB safety limit")
    padded_length = _align4(byte_count)
    _need(data, offset, padded_length, end, "UnicodeString bytes/padding")
    raw = data[offset:offset + byte_count]
    padding = data[offset + byte_count:offset + padded_length]
    value, decode_error = _decode(raw, "utf-16le")
    info = {
        "raw_value": raw,
        "length_field": char_count,
        "encoding": "utf-16le",
        "padding": padding,
        "padding_nonzero": any(padding),
    }
    if decode_error:
        info["decode_error"] = decode_error
    return value, info, offset + padded_length


def _read_blob(data: bytes, offset: int, end: int) -> tuple[bytes, dict[str, Any], int]:
    length, offset = _read_u32(data, offset, end, "BLOB length")
    if length > _MAX_VALUE_BYTES:
        raise PropertySetError("BLOB exceeds 64 MiB safety limit")
    _need(data, offset, length, end, "BLOB bytes")
    raw = data[offset:offset + length]
    return raw, {"raw_value": raw, "length_field": length, "blob": True}, offset + length


def _decode_scalar(
    data: bytes, offset: int, end: int, vt: int, codepage: int,
    *, vector_element: bool = False, depth: int = 0,
) -> tuple[Any, dict[str, Any], int]:
    if depth > 8:
        raise PropertySetError("PROPVARIANT nesting exceeds safety limit")
    info: dict[str, Any] = {}
    fixed = {
        0: (0, None), 1: (0, None),
        2: (2, "h"), 3: (4, "i"), 4: (4, "f"), 5: (8, "d"),
        6: (8, "q"), 7: (8, "d"), 10: (4, "i"), 11: (2, "h"),
        16: (1, "b"), 17: (1, "B"), 18: (2, "H"), 19: (4, "I"),
        20: (8, "q"), 21: (8, "Q"), 22: (4, "i"), 23: (4, "I"),
        64: (8, "Q"),
    }
    if vt in fixed:
        size, fmt = fixed[vt]
        _need(data, offset, size, end, f"VT_{_VT_NAMES.get(vt, vt)}")
        raw = data[offset:offset + size]
        value = None if fmt is None else struct.unpack("<" + fmt, raw)[0]
        offset += size
        if not vector_element and vt in (2, 11, 16, 17, 18):
            pad = _align4(size) - size
            _need(data, offset, pad, end, "scalar alignment padding")
            info["padding"] = data[offset:offset + pad]
            info["padding_nonzero"] = any(info["padding"])
            offset += pad
        if vt == 6:
            value = Decimal(value) / Decimal(10000)
        elif vt == 64:
            info["filetime"] = value
            value = _filetime(value)
        elif vt == 11:
            value = bool(value)
        info["raw_value"] = raw
        return value, info, offset

    if vt == 12:  # VT_VARIANT contains another TypedPropertyValue.
        value, info, offset = _decode_variant(data, offset, end, codepage, depth=depth + 1)
        info["nested_variant"] = True
        return value, info, offset
    if vt in (8, 30):
        value, info, offset = _read_codepage_string(data, offset, end, codepage)
        return value, info, offset
    if vt == 31:
        value, info, offset = _read_unicode_string(data, offset, end)
        return value, info, offset
    if vt in (65, 70):
        value, info, offset = _read_blob(data, offset, end)
        info["vartype"] = _VT_NAMES.get(vt)
        return value, info, offset
    if vt == 72:
        _need(data, offset, 16, end, "CLSID property")
        raw = data[offset:offset + 16]
        offset += 16
        return str(uuid.UUID(bytes_le=raw)).upper(), {"raw_value": raw}, offset
    if vt == 71:
        total_size, offset = _read_u32(data, offset, end, "ClipboardData size")
        if total_size < 4 or total_size > _MAX_VALUE_BYTES:
            raise PropertySetError("ClipboardData size is invalid or exceeds 64 MiB safety limit")
        packet_end = offset + total_size
        _need(data, offset, total_size, end, "ClipboardData packet")
        clip_format, offset = _read_u32(data, offset, packet_end, "ClipboardData format")
        payload_size = total_size - 4
        payload = data[offset:offset + payload_size]
        offset += payload_size
        padded_end = _align4(offset)
        _need(data, offset, padded_end - offset, end, "ClipboardData padding")
        padding = data[offset:padded_end]
        return payload, {
            "clipboard_format": clip_format,
            "raw_value": payload,
            "length_field": total_size,
            "padding": padding,
            "padding_nonzero": any(padding),
        }, padded_end
    if vt == 73:
        _need(data, offset, 16, end, "VersionedStream GUID")
        version_guid = str(uuid.UUID(bytes_le=data[offset:offset + 16])).upper()
        offset += 16
        name, string_info, offset = _read_unicode_string(data, offset, end)
        return {"version_guid": version_guid, "stream_name": name}, {
            "raw_value": string_info["raw_value"],
            "stream_name": name,
            "version_guid": version_guid,
        }, offset
    if vt in (66, 67, 68, 69):
        name, info, offset = _read_unicode_string(data, offset, end)
        info["indirect_property_name"] = True
        return name, info, offset
    if vt == 14:
        _need(data, offset, 16, end, "DECIMAL property")
        reserved, scale, sign, high, low = struct.unpack_from("<HBBIQ", data, offset)
        if scale > 28 or sign not in (0, 0x80):
            raise PropertySetError("invalid DECIMAL scale/sign")
        integer = (high << 64) | low
        value = Decimal(integer).scaleb(-scale)
        if sign:
            value = -value
        raw = data[offset:offset + 16]
        return value, {"raw_value": raw, "reserved": reserved, "scale": scale, "sign": sign}, offset + 16
    return None, {"unsupported": True, "raw_value": data[offset:end]}, end


def _decode_variant(
    data: bytes, offset: int, end: int, codepage: int, *, depth: int = 0
) -> tuple[Any, dict[str, Any], int]:
    if depth > 8:
        raise PropertySetError("PROPVARIANT nesting exceeds safety limit")
    _need(data, offset, 4, end, "TypedPropertyValue header")
    start = offset
    vt, reserved = struct.unpack_from("<HH", data, offset)
    offset += 4
    base = vt & 0x0FFF
    flags = vt & 0xF000
    info: dict[str, Any] = {
        "vartype": vt,
        "vartype_name": (
            "VECTOR|" + _VT_NAMES.get(base, f"VT_{base}") if flags == 0x1000
            else "ARRAY|" + _VT_NAMES.get(base, f"VT_{base}") if flags == 0x2000
            else _VT_NAMES.get(base, f"VT_{base}")
        ),
        "reserved": reserved,
    }
    if reserved:
        raise PropertySetError("TypedPropertyValue reserved padding MUST be zero")
    if flags == 0x2000:
        info["unsupported"] = True
        info["raw"] = data[start:end]
        return None, info, end
    if flags == 0x1000:
        count, offset = _read_u32(data, offset, end, "VectorHeader count")
        if count > _MAX_VECTOR_COUNT:
            raise PropertySetError("property vector count exceeds safety limit")
        values = []
        if base in (2, 11, 16, 17, 18):
            size = {2: 2, 11: 2, 16: 1, 17: 1, 18: 2}[base]
            _need(data, offset, count * size, end, "fixed-width property vector")
            packed = data[offset:offset + count * size]
            fmt = {2: "h", 11: "h", 16: "b", 17: "B", 18: "H"}[base]
            values = list(struct.unpack("<" + fmt * count, packed)) if count else []
            if base == 11:
                values = [bool(value) for value in values]
            offset += count * size
            pad = _align4(count * size) - count * size
            _need(data, offset, pad, end, "property vector alignment padding")
            info["padding"] = data[offset:offset + pad]
            info["padding_nonzero"] = any(info["padding"])
            offset += pad
        else:
            for _ in range(count):
                if base == 12:
                    value, _, offset = _decode_variant(data, offset, end, codepage, depth=depth + 1)
                else:
                    value, _, offset = _decode_scalar(
                        data, offset, end, base, codepage, vector_element=True, depth=depth + 1
                    )
                values.append(value)
        info["vector"] = True
        info["count"] = count
        info["raw"] = data[start:offset]
        return values, info, offset
    if flags:
        info["unsupported_flags"] = flags
        info["unsupported"] = True
        info["raw"] = data[start:end]
        return None, info, end

    value, scalar_info, offset = _decode_scalar(data, offset, end, base, codepage, depth=depth + 1)
    info.update(scalar_info)
    info["raw"] = data[start:offset]
    return value, info, offset


def _dictionary(raw: bytes, codepage: int) -> tuple[dict[int, str], list[dict[str, Any]]]:
    if len(raw) < 4:
        raise PropertySetError("property dictionary is truncated")
    count = struct.unpack_from("<I", raw, 0)[0]
    if count > _MAX_PROPERTY_COUNT:
        raise PropertySetError("property dictionary count exceeds safety limit")
    offset = 4
    unicode_names = codepage == 1200
    codec = _codec(codepage)
    values: dict[int, str] = {}
    entries = []
    for _ in range(count):
        _need(raw, offset, 8, len(raw), "dictionary entry header")
        pid, length = struct.unpack_from("<II", raw, offset)
        offset += 8
        if length > _MAX_VALUE_BYTES:
            raise PropertySetError("dictionary name exceeds safety limit")
        byte_count = length * 2 if unicode_names else length
        if byte_count > _MAX_VALUE_BYTES:
            raise PropertySetError("dictionary name exceeds safety limit")
        pad = _align4(byte_count) - byte_count if unicode_names else 0
        _need(raw, offset, byte_count + pad, len(raw), "dictionary name")
        encoded = raw[offset:offset + byte_count]
        padding = raw[offset + byte_count:offset + byte_count + pad]
        value, decode_error = _decode(encoded, "utf-16le" if unicode_names else codec)
        offset += byte_count + pad
        entries.append({
            "property_id": pid,
            "name": value,
            "raw": encoded,
            "padding": padding,
            "padding_nonzero": any(padding),
            "decode_error": decode_error,
        })
        if value is not None:
            values[pid] = value
    return values, entries


def parse_property_set_stream(
    data: bytes, *, ansi_encoding: str | None = None,
    max_size: int | None = _DEFAULT_MAX_STREAM_SIZE,
) -> dict[str, Any]:
    """Decode a simple MS-OLEPS PropertySetStream.

    The default 2 MiB limit follows the MS-OLEPS recommended maximum. Set
    max_size=None to opt out. Non-simple property-set storages are inventoried
    by the caller; this function parses only the stream representation.
    """
    data = bytes(data)
    if max_size is not None and len(data) > max_size:
        raise PropertySetError(f"property-set stream exceeds configured limit ({max_size} bytes)")
    if len(data) < 28:
        raise PropertySetError("property-set stream is shorter than 28-byte header")
    byte_order, version, system_id = struct.unpack_from("<HHI", data, 0)
    if byte_order != 0xFFFE:
        raise PropertySetError("property-set byte order marker must be 0xFFFE")
    if version not in (0, 1):
        raise PropertySetError(f"unsupported property-set stream version: {version}")
    clsid_raw = data[8:24]
    count = struct.unpack_from("<I", data, 24)[0]
    if count > 64:
        raise PropertySetError("property-set section count exceeds safety limit")
    descriptor_end = 28 + count * 20
    _need(data, 28, count * 20, len(data), "property-set descriptors")
    descriptors = []
    for index in range(count):
        pos = 28 + index * 20
        fmtid = str(uuid.UUID(bytes_le=data[pos:pos + 16])).upper()
        section_offset = struct.unpack_from("<I", data, pos + 16)[0]
        if section_offset < descriptor_end or section_offset + 8 > len(data) or section_offset % 4:
            raise PropertySetError("property-set section offset is outside/alignment-invalid")
        descriptors.append((fmtid, section_offset))

    sections = []
    section_ranges = []
    for fmtid, base in descriptors:
        size, property_count = struct.unpack_from("<II", data, base)
        if size < 8 or base + size > len(data) or property_count > _MAX_PROPERTY_COUNT:
            raise PropertySetError("invalid property-set section size/count")
        section_end = base + size
        section_ranges.append((base, section_end))
        _need(data, base + 8, property_count * 8, section_end, "property table")
        table = []
        seen_ids = set()
        seen_offsets = set()
        for index in range(property_count):
            pid, relative = struct.unpack_from("<II", data, base + 8 + index * 8)
            if pid in seen_ids:
                raise PropertySetError(f"duplicate property identifier: {pid}")
            if relative < 8 + property_count * 8 or relative >= size or relative % 4:
                raise PropertySetError(f"property {pid} offset is outside section or unaligned")
            if relative in seen_offsets:
                raise PropertySetError("multiple properties point to the same value offset")
            seen_ids.add(pid)
            seen_offsets.add(relative)
            table.append((pid, base + relative))
        table.sort(key=lambda pair: pair[1])
        raw_properties: dict[int, bytes] = {}
        property_ends: dict[int, int] = {}
        for index, (pid, prop_offset) in enumerate(table):
            prop_end = table[index + 1][1] if index + 1 < len(table) else section_end
            raw_properties[pid] = data[prop_offset:prop_end]
            property_ends[prop_offset] = prop_end

        warnings = []
        codepage = 1252
        if 1 in raw_properties:
            codepage_raw = raw_properties[1]
            if len(codepage_raw) < 8 or struct.unpack_from("<H", codepage_raw, 0)[0] != 2:
                warnings.append("CodePage property is not a complete VT_I2")
            else:
                codepage = struct.unpack_from("<h", codepage_raw, 4)[0]
                if codepage <= 0:
                    warnings.append(f"invalid CodePage value: {codepage}; using cp1252")
                    codepage = 1252
        else:
            warnings.append("required CodePage property (PID 1) is missing; using cp1252")

        dictionary: dict[int, str] = {}
        dictionary_entries = []
        if 0 in raw_properties:
            try:
                dictionary, dictionary_entries = _dictionary(raw_properties[0], codepage)
            except PropertySetError as exc:
                warnings.append(f"Dictionary parse failed: {exc}")
                dictionary_entries = [{"raw": raw_properties[0], "parse_error": str(exc)}]

        properties = {}
        for pid, prop_offset in table:
            raw = raw_properties[pid]
            if pid == 0:
                properties[pid] = {"name": "Dictionary", "value": dictionary_entries, "raw": raw}
                continue
            try:
                value, typed, consumed = _decode_variant(
                    data, prop_offset, property_ends[prop_offset], codepage
                )
                if consumed < property_ends[prop_offset]:
                    trailing = data[consumed:property_ends[prop_offset]]
                    typed["trailing_raw"] = trailing
                    typed["trailing_nonzero"] = any(trailing)
            except Exception as exc:
                value, typed = None, {"parse_error": str(exc), "raw": raw}
            if fmtid == SUMMARY_INFORMATION:
                standard_name = SUMMARY_PROPERTY_NAMES.get(pid)
            elif fmtid == DOCUMENT_SUMMARY_INFORMATION:
                standard_name = DOCUMENT_SUMMARY_PROPERTY_NAMES.get(pid)
            else:
                standard_name = None
            properties[pid] = {
                "name": dictionary.get(pid) or standard_name,
                "value": value,
                "typed_value": typed,
                "raw": raw,
            }

        sections.append({
            "fmtid": fmtid,
            "section_offset": base,
            "section_size": size,
            "property_count": property_count,
            "codepage": codepage,
            "dictionary": dictionary,
            "dictionary_entries": dictionary_entries,
            "properties": properties,
            "warnings": warnings,
            "raw": data[base:section_end],
        })

    ordered_ranges = sorted(section_ranges)
    for (_, previous_end), (next_start, _) in zip(ordered_ranges, ordered_ranges[1:]):
        if next_start < previous_end:
            raise PropertySetError("property-set sections overlap")

    # Keep bytes not assigned to a section (alignment gaps or producer-specific
    # trailing data) visible instead of silently dropping them from the detail view.
    unclaimed_ranges = []
    cursor = descriptor_end
    for start, end in ordered_ranges:
        if start > cursor:
            unclaimed_ranges.append({"offset": cursor, "raw": data[cursor:start]})
        cursor = max(cursor, end)
    if cursor < len(data):
        unclaimed_ranges.append({"offset": cursor, "raw": data[cursor:]})

    return {
        "byte_order": byte_order,
        "version": version,
        "system_identifier": system_id,
        "class_id_raw": clsid_raw,
        "section_count": count,
        "sections": sections,
        "unclaimed_ranges": unclaimed_ranges,
        "trailing_raw": data[cursor:] if cursor <= len(data) else b"",
        "ansi_encoding_hint": ansi_encoding,
        "size_bytes": len(data),
        "max_size": max_size,
    }
