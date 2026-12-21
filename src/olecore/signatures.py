"""Explicit file-signature detection for embedded payloads.

Signatures are evidence, not an invitation to infer a filename.  Extensions
are metadata hints only; original bytes are always retained unchanged.
"""
from __future__ import annotations

from dataclasses import dataclass

from .model import SignatureMatch


@dataclass(frozen=True)
class SignatureSpec:
    format_id: str
    signature: bytes
    offset: int = 0
    extension: str | None = None


class SignatureRegistry:
    def __init__(self, specs=()):
        self._specs: list[SignatureSpec] = list(specs)

    def register(self, spec: SignatureSpec, *, replace: bool = False):
        if any(item.format_id == spec.format_id for item in self._specs):
            if not replace:
                raise ValueError(f"duplicate signature format_id: {spec.format_id}")
            self._specs = [item for item in self._specs if item.format_id != spec.format_id]
        self._specs.append(spec)

    @property
    def specs(self):
        return tuple(self._specs)

    def detect(self, data: bytes) -> SignatureMatch | None:
        matches = [
            item for item in self._specs
            if item.signature and item.offset >= 0
            and data[item.offset:item.offset + len(item.signature)] == item.signature
        ]
        if not matches:
            return None
        item = max(matches, key=lambda candidate: len(candidate.signature))
        return SignatureMatch(item.format_id, item.offset, item.signature, item.extension)


DEFAULT_SIGNATURES = SignatureRegistry([
    SignatureSpec("cfb", bytes.fromhex("D0CF11E0A1B11AE1")),
    SignatureSpec("pdf", b"%PDF-", extension=".pdf"),
    SignatureSpec("png", bytes.fromhex("89504E470D0A1A0A"), extension=".png"),
    SignatureSpec("jpeg", bytes.fromhex("FFD8FF"), extension=".jpg"),
    SignatureSpec("gif", b"GIF87a", extension=".gif"),
    SignatureSpec("gif", b"GIF89a", extension=".gif"),
    SignatureSpec("tiff", bytes.fromhex("49492A00"), extension=".tif"),
    SignatureSpec("tiff", bytes.fromhex("4D4D002A"), extension=".tif"),
    SignatureSpec("bmp", b"BM", extension=".bmp"),
    SignatureSpec("webp", b"WEBP", offset=8, extension=".webp"),
    SignatureSpec("zip", bytes.fromhex("504B0304"), extension=".zip"),
    SignatureSpec("zip", bytes.fromhex("504B0506"), extension=".zip"),
    SignatureSpec("zip", bytes.fromhex("504B0708"), extension=".zip"),
    SignatureSpec("7zip", bytes.fromhex("377ABCAF271C"), extension=".7z"),
    SignatureSpec("rar", bytes.fromhex("526172211A0700"), extension=".rar"),
    SignatureSpec("rar", bytes.fromhex("526172211A070100"), extension=".rar"),
    SignatureSpec("gzip", bytes.fromhex("1F8B08"), extension=".gz"),
    SignatureSpec("bzip2", b"BZh", extension=".bz2"),
    SignatureSpec("xz", bytes.fromhex("FD377A585A00"), extension=".xz"),
    SignatureSpec("rtf", b"{\\rtf", extension=".rtf"),
    SignatureSpec("sqlite", b"SQLite format 3\\x00", extension=".sqlite"),
    SignatureSpec("ole-cfb", bytes.fromhex("D0CF11E0A1B11AE1")),
])


def detect_signature(data: bytes, registry: SignatureRegistry = DEFAULT_SIGNATURES):
    return registry.detect(data)
