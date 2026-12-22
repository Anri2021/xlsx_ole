"""Safe identification helpers for common OLE moniker classes.

Monikers are attacker-controlled references, not instructions. This module only
decodes bounded textual hints and never resolves files, URLs, UNC paths or COM.
"""
from __future__ import annotations

import struct

MONIKER_TYPES = {
    "00000303-0000-0000-C000-000000000046": "FileMoniker",
    "00000304-0000-0000-C000-000000000046": "ItemMoniker",
    "00000305-0000-0000-C000-000000000046": "AntiMoniker",
    "00000309-0000-0000-C000-000000000046": "CompositeMoniker",
    "79EAC9E0-BAF9-11CE-8C82-00AA004BA90B": "URLMoniker",
    "00000306-0000-0000-C000-000000000046": "PointerMoniker",
}


def _text_candidate(raw: bytes) -> str | None:
    candidates = []
    for codec in ("utf-16le", "utf-8", "cp1252"):
        try:
            value = raw.decode(codec).rstrip("\x00")
        except (LookupError, UnicodeDecodeError):
            continue
        if value and "\x00" not in value and sum(ch.isprintable() for ch in value) / len(value) > 0.9:
            candidates.append(value)
    return candidates[0] if candidates else None


def parse_moniker(clsid: str | None, data: bytes) -> dict:
    """Return a descriptive, non-resolving interpretation of a moniker payload."""
    kind = MONIKER_TYPES.get((clsid or "").upper(), "UnknownMoniker")
    raw = bytes(data)
    result = {"clsid": clsid, "kind": kind, "raw": raw, "display_hint": None,
              "is_resolvable": False}
    if kind == "URLMoniker":
        candidates = [raw]
        if len(raw) >= 4:
            length = struct.unpack_from("<I", raw, 0)[0]
            if length <= len(raw) - 4:
                candidates.insert(0, raw[4:4 + length])
        for candidate in candidates:
            hint = _text_candidate(candidate)
            if hint and (":" in hint or hint.startswith(("//", "\\\\"))):
                result["display_hint"] = hint
                break
    elif kind == "FileMoniker":
        # FileMoniker is a structured, versioned record rather than a plain
        # string. Identify it, but leave its path opaque rather than guessing.
        result["path_decode_status"] = "opaque_versioned_structure"
    elif kind == "ItemMoniker":
        if len(raw) >= 4:
            delimiter_size = struct.unpack_from("<I", raw, 0)[0]
            if delimiter_size <= len(raw) - 4:
                delimiter = _text_candidate(raw[4:4 + delimiter_size])
                result["delimiter_hint"] = delimiter
                offset = 4 + delimiter_size
                if offset + 4 <= len(raw):
                    item_size = struct.unpack_from("<I", raw, offset)[0]
                    if item_size <= len(raw) - offset - 4:
                        result["display_hint"] = _text_candidate(raw[offset + 4:offset + 4 + item_size])
    elif kind == "AntiMoniker":
        result["component_count"] = len(raw) // 4 if len(raw) % 4 == 0 else None
    return result
