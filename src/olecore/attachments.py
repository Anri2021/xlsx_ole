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
):
    """Read and parse the objects already enumerated by an XLSX manifest."""
    result = []
    with zipfile.ZipFile(source) as package:
        for obj in objects:
            updated = replace(obj)
            if updated.embedding_part and updated.raw_blob is None:
                try:
                    updated.raw_blob = package.read(updated.embedding_part)
                except KeyError:
                    updated.read_error = "embedding part missing"
            if updated.icon_part and updated.icon_blob is None:
                try:
                    updated.icon_blob = package.read(updated.icon_part)
                except KeyError:
                    updated.read_error = (updated.read_error + "; " if updated.read_error else "") + "icon part missing"
            parsed = (
                parse_ole(
                    updated.raw_blob,
                    registry=registry,
                    ansi_encoding=ansi_encoding,
                    include_stream_blobs=include_stream_blobs,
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
):
    """One-call XLSX attachment extraction; no manifest plumbing is required."""
    manifest = read_xlsx_manifest(source)
    return read_attachments(
        source,
        manifest.objects,
        registry=registry,
        ansi_encoding=ansi_encoding,
        include_stream_blobs=include_stream_blobs,
    )
