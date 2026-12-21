"""Declarative stream codecs and safe in-place CFB stream patching.

Creating a new Compound File is a different operation from serializing one
stream. The patch helper reuses olefile's supported fixed-length write API;
it does not create directory entries or resize streams.
"""
from __future__ import annotations

import os
import tempfile
from pathlib import Path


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



class CfbpyCompoundFileBuilder(CompoundFileBuilder):
    """Optional CFB v3 writer backed by the external cfbpy package.

    The input is a mapping of stream paths to bytes. Storage directories are
    created from those paths. The result is reopened with olefile and every
    stream is compared byte-for-byte before it is returned.
    """

    def build(self, streams):
        try:
            from cfbpy import compress
        except ImportError as exc:
            raise RuntimeError(
                "Install the optional CFB writer extra: pip install olecore-xlsx[cfbwriter]"
            ) from exc
        try:
            import olefile
        except ImportError as exc:
            raise RuntimeError("olefile is required to validate newly built CFB files") from exc

        expected = {}
        for raw_path, raw_data in streams.items():
            if isinstance(raw_path, str):
                parts = [part for part in raw_path.replace(chr(92), "/").split("/") if part]
            else:
                parts = list(raw_path)
            if not parts or any(
                not isinstance(part, str) or part in ("", ".", "..")
                or "/" in part or chr(92) in part or "\\x00" in part
                for part in parts
            ):
                raise ValueError(f"invalid CFB stream path: {raw_path!r}")
            key = tuple(parts)
            folded = tuple(part.casefold() for part in key)
            if folded in expected:
                raise ValueError(f"duplicate case-insensitive CFB stream path: {raw_path!r}")
            expected[folded] = bytes(raw_data)

        with tempfile.TemporaryDirectory(prefix="olecore-cfb-") as temporary:
            root = Path(temporary) / "source"
            root.mkdir()
            for folded_path, data in expected.items():
                # The original spelling is retained in this separate map.
                original = next(
                    tuple(key.split("/")) for key in []
                ) if False else None
            for raw_path, raw_data in streams.items():
                if isinstance(raw_path, str):
                    parts = [part for part in raw_path.replace(chr(92), "/").split("/") if part]
                else:
                    parts = list(raw_path)
                target = root.joinpath(*parts)
                target.parent.mkdir(parents=True, exist_ok=True)
                target.write_bytes(bytes(raw_data))

            output = Path(temporary) / "result.cfb"
            compress(str(root), str(output))
            data = output.read_bytes()
            if not data.startswith(CFB_MAGIC):
                raise ValueError("cfbpy returned an invalid CFB signature")
            with olefile.OleFileIO(output) as compound:
                actual_paths = compound.listdir(streams=True, storages=False)
                actual = {
                    tuple(part.casefold() for part in path): compound.openstream(path).read()
                    for path in actual_paths
                }
            if actual != expected:
                missing = sorted(set(expected) - set(actual))
                extra = sorted(set(actual) - set(expected))
                changed = sorted(key for key in set(expected) & set(actual) if expected[key] != actual[key])
                raise ValueError(
                    f"CFB writer validation failed (missing={missing}, extra={extra}, changed={changed})"
                )
            return data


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
