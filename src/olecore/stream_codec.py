"""Declarative stream codecs and safe in-place CFB stream patching.

Creating a new Compound File is a different operation from serializing one
stream. The patch helper reuses olefile's supported fixed-length write API;
it does not create directory entries or resize streams.
"""
from __future__ import annotations

import os
import tempfile


CFB_MAGIC = bytes.fromhex("D0CF11E0A1B11AE1")


def parse_stream(spec, data):
    parsed = spec.schema.parse(data)
    for key, value in spec.required_values.items():
        current = parsed.get(key) if isinstance(parsed, dict) else getattr(parsed, key, None)
        if current != value:
            return None
    return parsed


def build_stream(spec, values):
    data = spec.schema.build(values)
    if parse_stream(spec, data) is None:
        raise ValueError(f"built stream failed validation for {spec.format_id}")
    return data


class CompoundFileBuilder:
    """Adapter contract for an external full CFB writer implementation."""

    def build(self, streams):
        raise NotImplementedError


class OleFileStreamPatcher:
    """Patch existing CFB streams without changing their sizes.

    Updates map a tuple/list CFB stream path (or slash-delimited path) to
    replacement bytes. All target streams must already exist and have exactly
    the same byte length. The source is never modified in place.
    """

    def __init__(self, source: bytes):
        self.source = bytes(source)

    @staticmethod
    def _path(value):
        if isinstance(value, str):
            return [part for part in value.replace(chr(92), "/").split("/") if part]
        return list(value)

    def build(self, updates):
        if not self.source.startswith(CFB_MAGIC):
            raise ValueError("source is not a CFB compound file")
        try:
            import olefile
        except ImportError as exc:
            raise RuntimeError("Install olefile to patch CFB streams") from exc

        handle, path = tempfile.mkstemp(suffix=".cfb")
        try:
            with os.fdopen(handle, "wb") as stream:
                stream.write(self.source)
            with olefile.OleFileIO(path, write_mode=True) as ole:
                for stream_path, replacement in updates.items():
                    target = self._path(stream_path)
                    if not ole.exists(target):
                        raise KeyError(f"CFB stream does not exist: {'/'.join(target)}")
                    original_size = ole.get_size(target)
                    replacement = bytes(replacement)
                    if len(replacement) != original_size:
                        raise ValueError(
                            f"fixed-size update required for {'/'.join(target)}: "
                            f"{original_size} != {len(replacement)}"
                        )
                    ole.write_stream(target, replacement)
            with open(path, "rb") as stream:
                return stream.read()
        finally:
            try:
                os.unlink(path)
            except FileNotFoundError:
                pass


def build_compound_file(streams, *, builder):
    data = bytes(builder.build(streams))
    if not data.startswith(CFB_MAGIC):
        raise ValueError("builder did not return a CFB compound file")
    return data


def patch_compound_file(source: bytes, updates) -> bytes:
    """Return a patched copy of a CFB file; only same-length stream updates work."""
    return build_compound_file(updates, builder=OleFileStreamPatcher(source))
