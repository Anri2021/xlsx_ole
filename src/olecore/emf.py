"""Bounded text extraction from Enhanced Metafile (EMF) presentation images.

The returned text is only a display-name hint. It never changes or replaces
the EMF bytes, and callers must not treat it as authoritative file metadata.
"""
from __future__ import annotations

import re
from urllib.parse import unquote


_BIDI_RE = re.compile(r"[\u200e\u200f\u202a-\u202e\u2066-\u2069\ufeff]")
_HEBREW_RE = re.compile(r"[\u0590-\u05ff]")


def extract_emf_text(data: bytes, *, max_records: int = 100_000) -> tuple[str, ...]:
    """Extract bounded EMR_EXTTEXTOUTW strings from an EMF byte stream."""
    raw = bytes(data)
    if len(raw) < 88 or not isinstance(max_records, int) or max_records < 1:
        return ()
    # ENHMETAHEADER.dSignature is 0x464D4520 at byte offset 40.
    if raw[40:44] != b" EMF":
        return ()
    position = 0
    records = 0
    by_y: dict[int, list[tuple[int, str]]] = {}
    while position + 8 <= len(raw) and records < max_records:
        record_type = int.from_bytes(raw[position:position + 4], "little")
        record_size = int.from_bytes(raw[position + 4:position + 8], "little")
        if record_size < 8 or position + record_size > len(raw):
            break
        records += 1
        if record_type == 84 and record_size >= 76:  # EMR_EXTTEXTOUTW
            x = int.from_bytes(raw[position + 36:position + 40], "little", signed=True)
            y = int.from_bytes(raw[position + 40:position + 44], "little", signed=True)
            count = int.from_bytes(raw[position + 44:position + 48], "little")
            offset = int.from_bytes(raw[position + 48:position + 52], "little")
            if (
                0 < count <= 1_000_000
                and offset >= 76
                and position + offset + count * 2 <= position + record_size
            ):
                text = raw[position + offset:position + offset + count * 2].decode(
                    "utf-16le", errors="replace"
                )
                text = _BIDI_RE.sub("", text).strip("\x00")
                if text:
                    by_y.setdefault(y, []).append((x, text))
        if record_type == 14:  # EMR_EOF
            break
        position += record_size

    if not by_y:
        return ()
    hebrew = any(_HEBREW_RE.search(text) for items in by_y.values() for _, text in items)
    lines = []
    for y in sorted(by_y):
        items = by_y[y]
        items = sorted(items, key=lambda item: (-item[0] if hebrew else item[0]))
        line = "".join(text for _, text in items)
        if line:
            if "%" in line:
                line = unquote(line)
            lines.append(_BIDI_RE.sub("", line).strip())
    return tuple(line for line in lines if line)


def extract_emf_caption_name(data: bytes, expected_extension: str | None = None) -> str | None:
    """Return the first plausible EMF filename caption, if one is present."""
    for candidate in extract_emf_text(data):
        cleaned = candidate.strip()
        if not cleaned or cleaned.casefold() in {
            "adobe acrobat document", "acrobat document"
        }:
            continue
        suffix = cleaned.rsplit(".", 1)[-1] if "." in cleaned else ""
        if expected_extension and suffix:
            if "." + suffix.casefold() != expected_extension.casefold():
                continue
        if len(cleaned) > 1024 or any(ord(ch) < 32 for ch in cleaned):
            continue
        return cleaned
    return None
