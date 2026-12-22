"""Bounded reader for OLE Property Set streams (MS-OLEPS).

The parser intentionally returns raw property bytes alongside decoded values.
Unknown VARTYPEs and vendor-defined properties remain opaque instead of being
silently discarded. It is a read-only parser and never instantiates COM objects.
"""
from __future__ import annotations

import struct
from datetime import datetime, timedelta, timezone
from typing import Any


class PropertySetError(ValueError):
    """A malformed or truncated OLE property-set stream."""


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
    0: "EMPTY", 1: "NULL", 2: "I2", 3: "I4", 4: "R4", 5: "R8",
    6: "CY", 7: "DATE", 8: "BSTR", 10: "ERROR", 11: "BOOL",
    12: "VARIANT", 16: "I1", 17: "UI1", 18: "UI2", 19: "UI4",
    20: "I8", 21: "UI8", 30: "LPSTR", 31: "LPWSTR",
    64: "FILETIME", 65: "BLOB", 66: "STREAM", 67: "STORAGE",
    68: "STREAMED_OBJECT", 69: "STORED_OBJECT", 71: "BLOB_OBJECT",
    72: "CLSID",
}
_CP_MAP = {0: "cp1252", 874: "cp874", 932: "cp932", 936: "gbk",
           949: "cp949", 950: "cp950", 1200: "utf-16le", 1250: "cp1250",
           1251: "cp1251", 1252: "cp1252", 1253: "cp1253",
           1254: "cp1254", 1255: "cp1255", 1256: "cp1256",
           1257: "cp1257", 1258: "cp1258"}


def _need(data: bytes, offset: int, size: int, end: int, what: str) -> None:
    if offset < 0 or size < 0 or offset + size > end or end > len(data):
        raise PropertySetError(f"{what} exceeds property-set bounds")


def _u16(data: bytes, offset: int, end: int) -> tuple[int, int]:
    _need(data, offset, 2, end, "WORD")
    return struct.unpack_from("<H", data, offset)[0], offset + 2


def _u32(data: bytes, offset: int, end: int) -> tuple[int, int]:
    _need(data, offset, 4, end, "DWORD")
    return struct.unpack_from("<I", data, offset)[0], offset + 4


def _decode_text(raw: bytes, encoding: str, *, strip_nul: bool = True) -> str:
    value = raw.decode(encoding, errors="strict")
    return value.rstrip("\x00") if strip_nul else value


def _filetime(value: int) -> str | None:
    if not value:
        return None
    try:
        return (datetime(1601, 1, 1, tzinfo=timezone.utc)
                + timedelta(microseconds=value // 10)).isoformat()
    except (OverflowError, ValueError):
        return None


def _variant(data: bytes, offset: int, end: int, codepage: int,
             *, depth: int = 0) -> tuple[Any, dict[str, Any], int]:
    if depth > 8:
        raise PropertySetError("PROPVARIANT nesting exceeds safety limit")
    _need(data, offset, 4, end, "property VARTYPE header")
    vt, reserved = struct.unpack_from("<HH", data, offset)
    start = offset
    offset += 4
    base = vt & 0x0FFF
    flags = vt & 0xF000
    info: dict[str, Any] = {"vartype": vt, "vartype_name": _VT_NAMES.get(base, f"VT_{base}"),
                            "reserved": reserved, "raw": b""}
    if flags & 0x2000:  # VT_ARRAY is not a property-set scalar encoding.
        info["unsupported_flags"] = flags
        info["raw"] = data[start:end]
        return None, info, end
    if flags & 0x1000:  # VT_VECTOR
        count, offset = _u32(data, offset, end)
        if count > 100_000:
            raise PropertySetError("property vector count exceeds safety limit")
        values = []
        for _ in range(count):
            value, _, offset = _scalar(data, offset, end, base, codepage, depth + 1)
            values.append(value)
        info["vector"] = True
        info["raw"] = data[start:offset]
        return values, info, offset
    value, extra, offset = _scalar(data, offset, end, base, codepage, depth + 1)
    info.update(extra)
    info["raw"] = data[start:offset]
    return value, info, offset


def _scalar(data: bytes, offset: int, end: int, vt: int, codepage: int,
            depth: int) -> tuple[Any, dict[str, Any], int]:
    extra: dict[str, Any] = {}
    sizes = {0: 0, 1: 0, 2: 2, 3: 4, 4: 4, 5: 8, 6: 8,
             7: 8, 10: 4, 11: 2, 16: 1, 17: 1, 18: 2,
             19: 4, 20: 8, 21: 8, 64: 8}
    if vt in sizes:
        size = sizes[vt]
        _need(data, offset, size, end, "scalar property")
        raw = data[offset:offset + size]
        offset += size
        if vt in (0, 1):
            value = None
        elif vt == 2:
            value = struct.unpack("<h", raw)[0]
        elif vt == 3:
            value = struct.unpack("<i", raw)[0]
        elif vt == 4:
            value = struct.unpack("<f", raw)[0]
        elif vt == 5:
            value = struct.unpack("<d", raw)[0]
        elif vt == 6:
            value = struct.unpack("<q", raw)[0] / 10000.0
        elif vt == 7:
            value = struct.unpack("<d", raw)[0]
        elif vt == 10:
            value = struct.unpack("<I", raw)[0]
        elif vt == 11:
            value = bool(struct.unpack("<h", raw)[0])
        elif vt == 16:
            value = struct.unpack("<b", raw)[0]
        elif vt == 17:
            value = raw[0]
        elif vt == 18:
            value = struct.unpack("<H", raw)[0]
        elif vt == 19:
            value = struct.unpack("<I", raw)[0]
        elif vt == 20:
            value = struct.unpack("<q", raw)[0]
        elif vt == 21:
            value = struct.unpack("<Q", raw)[0]
        else:
            ticks = struct.unpack("<Q", raw)[0]
            value = _filetime(ticks)
            extra["filetime"] = ticks
        return value, extra, offset
    if vt in (30, 31, 65, 71):
        length, offset = _u32(data, offset, end)
        byte_count = length * 2 if vt == 31 else length
        if byte_count > 64 * 1024 * 1024:
            raise PropertySetError("string/BLOB property exceeds 64 MiB safety limit")
        _need(data, offset, byte_count, end, "string/BLOB value")
        raw = data[offset:offset + byte_count]
        offset += byte_count
        if vt == 30:
            codec = _CP_MAP.get(codepage, f"cp{codepage}" if codepage else "cp1252")
            try:
                value = _decode_text(raw, codec)
            except (LookupError, UnicodeDecodeError):
                value = None
                extra["decode_error"] = codec
        elif vt == 31:
            try:
                value = _decode_text(raw, "utf-16le")
            except UnicodeDecodeError:
                value = None
                extra["decode_error"] = "utf-16le"
        else:
            value = raw
            extra["blob"] = True
        extra["raw_value"] = raw
        extra["length_field"] = length
        return value, extra, offset
    if vt == 72:
        _need(data, offset, 16, end, "CLSID property")
        raw = data[offset:offset + 16]
        offset += 16
        import uuid
        return str(uuid.UUID(bytes_le=raw)), {"raw_value": raw}, offset
    # Unsupported values are bounded by the next property offset by caller.
    extra["unsupported"] = True
    extra["raw_value"] = data[offset:end]
    return None, extra, end


def _dictionary(raw: bytes, codepage: int) -> tuple[dict[int, str], list[dict[str, Any]]]:
    if len(raw) < 4:
        raise PropertySetError("property dictionary is truncated")
    count = struct.unpack_from("<I", raw, 0)[0]
    if count > 100_000:
        raise PropertySetError("property dictionary count exceeds safety limit")
    offset = 4
    codec = _CP_MAP.get(codepage, f"cp{codepage}" if codepage else "cp1252")
    values: dict[int, str] = {}
    entries = []
    for _ in range(count):
        _need(raw, offset, 8, len(raw), "dictionary entry")
        pid, char_count = struct.unpack_from("<II", raw, offset)
        offset += 8
        unit = 2 if codepage == 1200 else 1
        byte_count = char_count * unit
        _need(raw, offset, byte_count, len(raw), "dictionary name")
        encoded = raw[offset:offset + byte_count]
        offset += byte_count
        try:
            name = _decode_text(encoded, "utf-16le" if unit == 2 else codec)
        except (LookupError, UnicodeDecodeError):
            name = None
        if name is not None:
            values[pid] = name
        entries.append({"property_id": pid, "name": name, "raw": encoded})
        offset += (-byte_count) % 4
    return values, entries


def parse_property_set_stream(data: bytes, *, ansi_encoding: str | None = None) -> dict[str, Any]:
    """Decode a SummaryInformation/DocumentSummaryInformation property stream.

    All offsets are validated against both the stream and containing section.
    Property IDs and section/property raw bytes are retained for vendor fields.
    """
    data = bytes(data)
    if len(data) < 28:
        raise PropertySetError("property-set stream is shorter than 28-byte header")
    byte_order, version, system_id = struct.unpack_from("<HHI", data, 0)
    if byte_order != 0xFFFE:
        raise PropertySetError("property-set byte order marker must be 0xFFFE")
    clsid_raw = data[8:24]
    count = struct.unpack_from("<I", data, 24)[0]
    if count > 64:
        raise PropertySetError("property-set section count exceeds safety limit")
    _need(data, 28, count * 20, len(data), "property-set descriptors")
    import uuid
    descriptors = []
    for index in range(count):
        pos = 28 + index * 20
        fmtid = str(uuid.UUID(bytes_le=data[pos:pos + 16])).upper()
        section_offset = struct.unpack_from("<I", data, pos + 16)[0]
        if section_offset < 28 + count * 20 or section_offset + 8 > len(data):
            raise PropertySetError("property-set section offset is outside stream bounds")
        descriptors.append((fmtid, section_offset))

    sections = []
    for fmtid, base in descriptors:
        size, property_count = struct.unpack_from("<II", data, base)
        if size < 8 or base + size > len(data) or property_count > 100_000:
            raise PropertySetError("invalid property-set section size/count")
        section_end = base + size
        _need(data, base + 8, property_count * 8, section_end, "property table")
        table = []
        for index in range(property_count):
            pid, relative = struct.unpack_from("<II", data, base + 8 + index * 8)
            if relative < 8 + property_count * 8 or relative >= size:
                raise PropertySetError(f"property {pid} offset is outside section")
            table.append((pid, base + relative))
        table.sort(key=lambda pair: pair[1])
        raw_properties = {}
        property_ends = {}
        for index, (pid, prop_offset) in enumerate(table):
            prop_end = table[index + 1][1] if index + 1 < len(table) else section_end
            raw_properties[pid] = data[prop_offset:prop_end]
            property_ends[prop_offset] = prop_end

        codepage = 1252
        if 1 in raw_properties and len(raw_properties[1]) >= 6:
            try:
                codepage = struct.unpack_from("<H", raw_properties[1], 4)[0]
            except struct.error:
                pass
        dictionary = {}
        dictionary_entries = []
        if 0 in raw_properties:
            try:
                dictionary, dictionary_entries = _dictionary(raw_properties[0], codepage)
            except PropertySetError:
                dictionary_entries = [{"raw": raw_properties[0], "parse_error": True}]

        properties = {}
        for pid, prop_offset in table:
            raw = raw_properties[pid]
            if pid == 0:
                properties[pid] = {"name": "Dictionary", "value": dictionary_entries, "raw": raw}
                continue
            try:
                value, typed, _ = _variant(data, prop_offset, property_ends[prop_offset], codepage)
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
            "properties": properties,
            "raw": data[base:section_end],
        })

    return {
        "byte_order": byte_order,
        "version": version,
        "system_identifier": system_id,
        "class_id_raw": clsid_raw,
        "section_count": count,
        "sections": sections,
        "trailing_raw": b"",
        "ansi_encoding_hint": ansi_encoding,
    }
