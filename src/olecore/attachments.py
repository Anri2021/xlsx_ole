"""Read embedded blobs and icons from XLSX packages."""
from __future__ import annotations

from dataclasses import replace
import zipfile

from .parser import parse_ole
from .xlsx import read_xlsx_manifest


def read_attachments(
    source,
    objects,
    *,
    registry=None,
    ansi_encoding=None,
    include_stream_blobs=True,
    max_blob_size: int = 64 * 1024 * 1024,
    signature_registry=None,
    max_nesting_depth: int = 1,
    max_nested_bytes: int = 32 * 1024 * 1024,
    max_stream_bytes: int | None = None,
    max_total_stream_bytes: int | None = None,
    max_directory_entries: int | None = 100_000,
):
    """Read/parse manifest objects without bypassing the blob-size safety cap."""
    if not isinstance(max_blob_size, int) or max_blob_size < 1:
        raise ValueError("max_blob_size must be a positive integer")
    result = []
    with zipfile.ZipFile(source) as package:
        for obj in objects:
            updated = replace(obj)
            if updated.raw_blob is not None and len(updated.raw_blob) > max_blob_size:
                updated.raw_blob = None
                updated.read_error = (
                    (updated.read_error + "; " if updated.read_error else "")
                    + f"embedding exceeds max_blob_size ({len(obj.raw_blob)} > {max_blob_size})"
                )
            if updated.icon_blob is not None and len(updated.icon_blob) > max_blob_size:
                updated.icon_blob = None
                updated.read_error = (
                    (updated.read_error + "; " if updated.read_error else "")
                    + f"icon exceeds max_blob_size ({len(obj.icon_blob)} > {max_blob_size})"
                )
            if updated.embedding_part and updated.raw_blob is None:
                try:
                    info = package.getinfo(updated.embedding_part)
                    if info.file_size > max_blob_size:
                        raise ValueError(
                            f"embedding exceeds max_blob_size ({info.file_size} > {max_blob_size})"
                        )
                    updated.raw_blob = package.read(info)
                except KeyError:
                    updated.read_error = (updated.read_error + "; " if updated.read_error else "") + "embedding part missing"
                except (ValueError, zipfile.BadZipFile, OSError, RuntimeError) as exc:
                    updated.read_error = (updated.read_error + "; " if updated.read_error else "") + str(exc)
            if updated.icon_part and updated.icon_blob is None:
                try:
                    info = package.getinfo(updated.icon_part)
                    if info.file_size > max_blob_size:
                        raise ValueError(
                            f"icon exceeds max_blob_size ({info.file_size} > {max_blob_size})"
                        )
                    updated.icon_blob = package.read(info)
                except KeyError:
                    updated.read_error = (updated.read_error + "; " if updated.read_error else "") + "icon part missing"
                except (ValueError, zipfile.BadZipFile, OSError, RuntimeError) as exc:
                    updated.read_error = (updated.read_error + "; " if updated.read_error else "") + str(exc)
            parsed = (
                parse_ole(
                    updated.raw_blob,
                    registry=registry,
                    ansi_encoding=ansi_encoding,
                    include_stream_blobs=include_stream_blobs,
                    signature_registry=signature_registry,
                    max_nesting_depth=max_nesting_depth,
                    max_nested_bytes=max_nested_bytes,
                    max_stream_bytes=max_stream_bytes,
                    max_total_stream_bytes=max_total_stream_bytes,
                    max_directory_entries=max_directory_entries,
                )
                if updated.raw_blob is not None else None
            )
            result.append((updated, parsed))
    return result


def read_xlsx_attachments(
    source,
    *,
    registry=None,
    ansi_encoding=None,
    include_stream_blobs=True,
    max_blob_size: int = 64 * 1024 * 1024,
    max_entries: int = 100_000,
    max_total_uncompressed: int = 512 * 1024 * 1024,
    max_xml_size: int = 16 * 1024 * 1024,
    signature_registry=None,
    max_nesting_depth: int = 1,
    max_nested_bytes: int = 32 * 1024 * 1024,
    max_stream_bytes: int | None = None,
    max_total_stream_bytes: int | None = None,
    max_directory_entries: int | None = 100_000,
):
    """One-call attachment extraction with manifest and blob safety limits."""
    manifest = read_xlsx_manifest(
        source, max_blob_size=max_blob_size, max_entries=max_entries,
        max_total_uncompressed=max_total_uncompressed, max_xml_size=max_xml_size,
    )
    return read_attachments(
        source,
        manifest.objects,
        registry=registry,
        ansi_encoding=ansi_encoding,
        include_stream_blobs=include_stream_blobs,
        max_blob_size=max_blob_size,
        signature_registry=signature_registry,
        max_nesting_depth=max_nesting_depth,
        max_nested_bytes=max_nested_bytes,
        max_stream_bytes=max_stream_bytes,
        max_total_stream_bytes=max_total_stream_bytes,
        max_directory_entries=max_directory_entries,
    )
