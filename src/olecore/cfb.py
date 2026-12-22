"""Generic Compound File Binary (CFB) catalog reader.

This module knows only the CFB container structure. It does not interpret
CompObj, Ole, Ole10Native, Property Sets, Office documents, or vendor streams.
All Storage/Stream directory entries are catalogued; semantic parsers are
layered on top by parser.py and the optional registry.
"""
from __future__ import annotations

import hashlib
import io
import struct
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Any

from .model import StorageRecord, StreamRecord

CFB_MAGIC = bytes.fromhex("D0CF11E0A1B11AE1")


class CfbError(ValueError):
    """Invalid CFB structure or unsupported container."""


@dataclass
class CfbCatalog:
    """Lossless directory catalog of a CFB file.

    stream_data always contains bytes for streams successfully read,
    independent of StreamRecord.blob. Set include_stream_blobs=False to avoid
    a second copy in the public stream record while semantic parsers still
    have temporary access to the bytes.
    """

    raw_blob: bytes
    container_info: dict[str, Any]
    streams: list[StreamRecord] = field(default_factory=list)
    storages: list[StorageRecord] = field(default_factory=list)
    stream_data: dict[tuple[str, ...], bytes] = field(default_factory=dict)
    storage_clsids: dict[tuple[str, ...], str | None] = field(default_factory=dict)
    stream_paths: list[list[str]] = field(default_factory=list)
    storage_paths: list[list[str]] = field(default_factory=list)
    metadata: dict[str, Any] = field(default_factory=dict)
    errors: list[str] = field(default_factory=list)


def _read_source(source: Any) -> bytes:
    if isinstance(source, (bytes, bytearray, memoryview)):
        return bytes(source)
    if isinstance(source, (str, Path)):
        return Path(source).read_bytes()
    if hasattr(source, "read"):
        value = source.read()
        if not isinstance(value, (bytes, bytearray, memoryview)):
            raise TypeError("file-like source must return bytes")
        return bytes(value)
    raise TypeError("source must be bytes-like, a filesystem path, or a binary file object")


def inspect_cfb_header(raw: bytes) -> dict[str, Any]:
    """Validate the fixed CFB header fields and return normalized metadata."""
    raw = bytes(raw)
    if len(raw) < 512:
        raise CfbError("CFB header is shorter than 512 bytes")
    if raw[:8] != CFB_MAGIC:
        raise CfbError("CFB signature is not present")
    minor, major = struct.unpack_from("<HH", raw, 24)
    byte_order = struct.unpack_from("<H", raw, 28)[0]
    sector_shift, mini_shift = struct.unpack_from("<HH", raw, 30)
    if byte_order != 0xFFFE or sector_shift not in (9, 12) or mini_shift != 6:
        raise CfbError("invalid CFB byte order or sector shifts")
    if major not in (3, 4) or (major == 3 and sector_shift != 9) or (major == 4 and sector_shift != 12):
        raise CfbError("CFB major version and sector size are inconsistent")
    directory_sector_count = struct.unpack_from("<I", raw, 40)[0]
    mini_stream_cutoff = struct.unpack_from("<I", raw, 56)[0]
    if major == 3 and directory_sector_count != 0:
        raise CfbError("CFB v3 directory sector count must be zero")
    if mini_stream_cutoff != 4096:
        raise CfbError("CFB mini stream cutoff must be 4096 bytes")
    if raw[34:40] != b"\x00" * 6:
        raise CfbError("CFB reserved header bytes must be zero")
    return {
        "signature": raw[:8],
        "header_clsid": raw[8:24],
        "minor_version": minor,
        "major_version": major,
        "byte_order": byte_order,
        "sector_size": 1 << sector_shift,
        "mini_sector_size": 1 << mini_shift,
        "directory_sector_count": directory_sector_count,
        "fat_sector_count": struct.unpack_from("<I", raw, 44)[0],
        "first_directory_sector": struct.unpack_from("<I", raw, 48)[0],
        "transaction_signature": struct.unpack_from("<I", raw, 52)[0],
        "mini_stream_cutoff": mini_stream_cutoff,
        "first_mini_fat_sector": struct.unpack_from("<I", raw, 60)[0],
        "mini_fat_sector_count": struct.unpack_from("<I", raw, 64)[0],
        "first_difat_sector": struct.unpack_from("<I", raw, 68)[0],
        "difat_sector_count": struct.unpack_from("<I", raw, 72)[0],
    }


def _safe_metadata_call(compound: Any, method: str, path: list[str]) -> Any:
    try:
        fn = getattr(compound, method, None)
        return fn(path) if callable(fn) else None
    except Exception:
        return None


def _to_datetime(value: Any) -> datetime | None:
    if isinstance(value, datetime):
        return value
    if isinstance(value, tuple) and len(value) >= 6:
        try:
            return datetime(*(int(item or 0) for item in value[:6]))
        except (TypeError, ValueError):
            return None
    return None


def _stream_size(compound: Any, path: list[str]) -> int | None:
    try:
        getter = getattr(compound, "get_size", None)
        value = getter(path) if callable(getter) else None
        return int(value) if value is not None else None
    except Exception:
        return None


def _validate_limit(name: str, value: int | None) -> None:
    if value is not None and (not isinstance(value, int) or value < 0):
        raise ValueError(f"{name} must be a non-negative integer or None")


def catalog_cfb(
    compound: Any,
    raw_blob: bytes,
    *,
    container_info: dict[str, Any] | None = None,
    include_stream_blobs: bool = True,
    max_stream_bytes: int | None = None,
    max_total_stream_bytes: int | None = None,
) -> CfbCatalog:
    """Build a generic catalog from an already-open olefile.OleFileIO handle."""
    _validate_limit("max_stream_bytes", max_stream_bytes)
    _validate_limit("max_total_stream_bytes", max_total_stream_bytes)
    raw_blob = bytes(raw_blob)
    info = container_info or inspect_cfb_header(raw_blob)
    catalog = CfbCatalog(raw_blob=raw_blob, container_info=dict(info))

    catalog.stream_paths = compound.listdir(streams=True, storages=False)
    catalog.storage_paths = compound.listdir(streams=False, storages=True)

    root_entry = getattr(compound, "root", None)
    root_clsid = getattr(root_entry, "clsid", None) if root_entry is not None else None
    try:
        root_created = _to_datetime(root_entry.getctime()) if root_entry is not None else None
    except Exception:
        root_created = None
    try:
        root_modified = _to_datetime(root_entry.getmtime()) if root_entry is not None else None
    except Exception:
        root_modified = None
    catalog.storage_clsids[()] = root_clsid
    catalog.storages.append(StorageRecord(
        (), clsid=root_clsid, created=root_created, modified=root_modified
    ))
    catalog.metadata["root_storage"] = {
        "clsid": root_clsid, "created": root_created, "modified": root_modified,
    }

    bytes_read = 0
    bytes_skipped = 0
    for path in catalog.stream_paths:
        key = tuple(path)
        known_size = _stream_size(compound, path)
        clsid = _safe_metadata_call(compound, "getclsid", path)
        created = _to_datetime(_safe_metadata_call(compound, "getctime", path))
        modified = _to_datetime(_safe_metadata_call(compound, "getmtime", path))
        skip_reason = None
        skip_status = None
        if max_stream_bytes is not None and known_size is not None and known_size > max_stream_bytes:
            skip_reason = f"stream exceeds max_stream_bytes ({known_size} > {max_stream_bytes})"
            skip_status = "skipped_size_limit"
        elif (
            max_total_stream_bytes is not None and known_size is not None
            and bytes_read + known_size > max_total_stream_bytes
        ):
            skip_reason = (
                "aggregate stream bytes exceed max_total_stream_bytes "
                f"({bytes_read + known_size} > {max_total_stream_bytes})"
            )
            skip_status = "skipped_total_limit"
        if skip_reason is not None:
            size = known_size if known_size is not None else 0
            bytes_skipped += size
            catalog.errors.append(f"stream {'/'.join(path)}: {skip_reason}")
            catalog.streams.append(StreamRecord(
                key, size, parse_error=skip_reason, clsid=clsid,
                created=created, modified=modified, read_status=skip_status,
            ))
            continue

        try:
            remaining_stream = (
                max_stream_bytes if max_stream_bytes is not None else None
            )
            remaining_total = (
                max_total_stream_bytes - bytes_read
                if max_total_stream_bytes is not None else None
            )
            if remaining_total is not None and remaining_total < 0:
                remaining_total = 0
            read_cap = min(
                value for value in (remaining_stream, remaining_total)
                if value is not None
            ) if remaining_stream is not None or remaining_total is not None else None
            handle = compound.openstream(path)
            data = handle.read(read_cap + 1) if read_cap is not None else handle.read()
            size = len(data)
            if max_stream_bytes is not None and size > max_stream_bytes:
                raise ValueError(f"stream exceeds max_stream_bytes ({size} > {max_stream_bytes})")
            if max_total_stream_bytes is not None and bytes_read + size > max_total_stream_bytes:
                raise ValueError(
                    "aggregate stream bytes exceed max_total_stream_bytes "
                    f"({bytes_read + size} > {max_total_stream_bytes})"
                )
            if known_size is not None and size != known_size:
                raise ValueError(
                    f"stream size mismatch: directory declares {known_size} bytes but reader returned {size}"
                )
            catalog.stream_data[key] = data
            bytes_read += size
            catalog.streams.append(StreamRecord(
                key, size, data if include_stream_blobs else None,
                clsid=clsid, created=created, modified=modified,
                sha256=hashlib.sha256(data).hexdigest(), read_status="read",
            ))
        except Exception as exc:
            size = known_size if known_size is not None else 0
            catalog.errors.append(f"stream {'/'.join(path)}: {exc}")
            catalog.streams.append(StreamRecord(
                key, size, parse_error=str(exc), clsid=clsid,
                created=created, modified=modified, read_status="read_error",
            ))

    for path in catalog.storage_paths:
        key = tuple(path)
        clsid = _safe_metadata_call(compound, "getclsid", path)
        catalog.storage_clsids[key] = clsid
        catalog.storages.append(StorageRecord(
            key,
            clsid=clsid,
            created=_to_datetime(_safe_metadata_call(compound, "getctime", path)),
            modified=_to_datetime(_safe_metadata_call(compound, "getmtime", path)),
        ))

    parsing_issues = []
    for item in getattr(compound, "parsing_issues", []) or []:
        try:
            kind, message = item
        except (TypeError, ValueError):
            kind, message = type(item), item
        parsing_issues.append({
            "type": getattr(kind, "__name__", str(kind)),
            "message": str(message),
        })
    catalog.metadata.update({
        "parsing_issues": parsing_issues,
        "stream_count": len(catalog.stream_paths),
        "storage_count": len(catalog.storages),
        "stream_bytes_read": bytes_read,
        "stream_bytes_skipped": bytes_skipped,
        "stream_catalog_complete": True,
        "stream_content_complete": len(catalog.stream_data) == len(catalog.stream_paths),
        "unread_stream_paths": [
            list(item.path) for item in catalog.streams if item.read_status != "read"
        ],
    })
    return catalog


def read_cfb_catalog(
    source: Any,
    *,
    include_stream_blobs: bool = True,
    max_stream_bytes: int | None = None,
    max_total_stream_bytes: int | None = None,
) -> CfbCatalog:
    """Open a CFB file and return its generic catalog without OLE format parsers.

    The original CFB bytes are always retained in raw_blob. If a resource
    limit is set, the directory entry and declared size of an unread stream are
    still returned with an explicit read_status and parse_error.
    """
    raw = _read_source(source)
    info = inspect_cfb_header(raw)
    try:
        import olefile
    except ImportError as exc:
        raise ImportError("Install olefile to read CFB streams: pip install olefile") from exc
    with olefile.OleFileIO(io.BytesIO(raw)) as compound:
        return catalog_cfb(
            compound, raw, container_info=info,
            include_stream_blobs=include_stream_blobs,
            max_stream_bytes=max_stream_bytes,
            max_total_stream_bytes=max_total_stream_bytes,
        )
