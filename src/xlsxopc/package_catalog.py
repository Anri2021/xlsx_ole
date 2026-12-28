"""Lossless-readable XLSX package and physical cell metadata catalog.

The original XLSX ZIP remains the canonical source. This module exposes each
package part and each physically stored worksheet cell without rewriting the
workbook or requiring openpyxl.
"""
from __future__ import annotations

import hashlib
import io
import os
import posixpath
import re
import sqlite3
import tempfile
import zipfile
import xml.etree.ElementTree as ET
from dataclasses import dataclass, field
from urllib.parse import unquote
from typing import Any, Iterator


class XlsxCatalogError(ValueError):
    """An XLSX package or worksheet part could not be catalogued safely."""


@dataclass(frozen=True)
class XlsxPackagePart:
    part_name: str
    content_type: str | None
    compression: str
    compressed_size: int
    size: int
    crc32: int
    sha256: str | None
    raw_blob: bytes | None
    read_status: str = "read"
    read_error: str | None = None


@dataclass(frozen=True)
class XlsxCellRecord:
    sheet_index: int
    sheet_name: str
    sheet_part: str
    cell_ref: str
    row: int
    column: int
    cell_type: str | None
    style_id: int | None
    formula: str | None
    formula_attributes: dict[str, str] = field(default_factory=dict)
    has_formula: bool = False
    value_raw: str | None = None
    value_text: str | None = None
    shared_string_index: int | None = None
    has_inline_string: bool = False


def _zip_source(source):
    if isinstance(source, (bytes, bytearray, memoryview)):
        return io.BytesIO(bytes(source))
    return source


def _open_zip(source):
    try:
        return zipfile.ZipFile(_zip_source(source))
    except (OSError, TypeError, ValueError, zipfile.BadZipFile) as exc:
        raise XlsxCatalogError("source is not a valid XLSX/OPC ZIP package") from exc


def _validate_package(package: zipfile.ZipFile, max_entries: int, max_total_uncompressed: int):
    if not isinstance(max_entries, int) or isinstance(max_entries, bool) or max_entries < 1:
        raise ValueError("max_entries must be a positive integer")
    if not isinstance(max_total_uncompressed, int) or isinstance(max_total_uncompressed, bool) or max_total_uncompressed < 1:
        raise ValueError("max_total_uncompressed must be a positive integer")
    infos = package.infolist()
    if len(infos) > max_entries:
        raise XlsxCatalogError(
            f"ZIP member count exceeds configured limit ({len(infos)} > {max_entries})"
        )
    names = set()
    normalized_names = set()
    total = 0
    for info in infos:
        name = info.filename
        if not name or "\x00" in name or name.startswith("/") or "\\" in name:
            raise XlsxCatalogError(f"invalid OPC ZIP member name: {name!r}")
        normalized = name.rstrip("/")
        parts = normalized.split("/")
        if (
            any(part in ("", ".", "..") for part in parts)
            or posixpath.normpath(normalized) != normalized
            or name.endswith("//")
        ):
            raise XlsxCatalogError(f"non-canonical OPC ZIP member name: {name!r}")
        if name in names or normalized in normalized_names:
            raise XlsxCatalogError(f"duplicate or colliding OPC ZIP member name: {name!r}")
        names.add(name)
        normalized_names.add(normalized)
        total += info.file_size
        if total > max_total_uncompressed:
            raise XlsxCatalogError(
                "ZIP uncompressed size exceeds configured limit "
                f"({total} > {max_total_uncompressed} bytes)"
            )
    return infos, names, total


def _content_type_lookup(
    package: zipfile.ZipFile, names: set[str], *, max_xml_size: int
) -> dict[str, str]:
    part = "[Content_Types].xml"
    if part not in names:
        return {}
    if package.getinfo(part).file_size > max_xml_size:
        raise XlsxCatalogError(
            f"[Content_Types].xml exceeds max_xml_size ({package.getinfo(part).file_size} > {max_xml_size})"
        )
    try:
        root = ET.fromstring(package.read(part))
    except (ET.ParseError, KeyError, OSError, RuntimeError) as exc:
        raise XlsxCatalogError("invalid [Content_Types].xml") from exc
    defaults = {}
    overrides = {}
    for node in root:
        tag = node.tag.rsplit("}", 1)[-1]
        if tag == "Default" and node.get("Extension") and node.get("ContentType"):
            defaults[node.get("Extension").casefold()] = node.get("ContentType")
        elif tag == "Override" and node.get("PartName") and node.get("ContentType"):
            overrides[node.get("PartName").lstrip("/")] = node.get("ContentType")
    result = {}
    for name in names:
        if name in overrides:
            result[name] = overrides[name]
        else:
            extension = name.rsplit(".", 1)[-1].casefold() if "." in name else ""
            if extension in defaults:
                result[name] = defaults[extension]
    return result


def read_xlsx_package_parts(
    source,
    *,
    max_entries: int = 100_000,
    max_total_uncompressed: int = 512 * 1024 * 1024,
    max_part_size: int | None = None,
    max_xml_size: int = 16 * 1024 * 1024,
    include_blobs: bool = True,
) -> tuple[XlsxPackagePart, ...]:
    """Return a complete inventory of ZIP parts and their byte hashes.

    include_blobs=True retains each decompressed member payload, preserving the
    historical behavior. With include_blobs=False, members are decompressed
    and hashed in bounded chunks but the bytes are not retained in each record;
    the original XLSX source ZIP remains the canonical copy and members can be
    read individually from it on demand.

    Parts over max_part_size stay in the catalog with an explicit skipped
    status. Retain the complete original ZIP bytes separately for byte-for-byte
    workbook reconstruction.
    """
    if not isinstance(max_entries, int) or isinstance(max_entries, bool) or max_entries < 1:
        raise ValueError("max_entries must be a positive integer")
    if not isinstance(max_total_uncompressed, int) or isinstance(max_total_uncompressed, bool) or max_total_uncompressed < 1:
        raise ValueError("max_total_uncompressed must be a positive integer")
    if max_part_size is not None and (
        not isinstance(max_part_size, int) or isinstance(max_part_size, bool) or max_part_size < 1
    ):
        raise ValueError("max_part_size must be a positive integer or None")
    if not isinstance(include_blobs, bool):
        raise TypeError("include_blobs must be boolean")
    if not isinstance(max_xml_size, int) or isinstance(max_xml_size, bool) or max_xml_size < 1:
        raise ValueError("max_xml_size must be a positive integer")

    with _open_zip(source) as package:
        infos, names, _ = _validate_package(package, max_entries, max_total_uncompressed)
        content_types = _content_type_lookup(package, names, max_xml_size=max_xml_size)
        records = []
        for info in infos:
            if info.is_dir():
                continue
            if max_part_size is not None and info.file_size > max_part_size:
                records.append(XlsxPackagePart(
                    part_name=info.filename,
                    content_type=content_types.get(info.filename),
                    compression=str(info.compress_type),
                    compressed_size=info.compress_size,
                    size=info.file_size,
                    crc32=info.CRC,
                    sha256=None,
                    raw_blob=None,
                    read_status="skipped_size_limit",
                    read_error=f"part exceeds max_part_size ({info.file_size} > {max_part_size})",
                ))
                continue
            try:
                digest_builder = hashlib.sha256()
                chunks = [] if include_blobs else None
                bytes_read = 0
                # Decompress in bounded chunks. Keep only the digest when the
                # caller has chosen the original ZIP as canonical BLOB owner.
                with package.open(info, "r") as member:
                    while True:
                        chunk = member.read(1024 * 1024)
                        if not chunk:
                            break
                        bytes_read += len(chunk)
                        digest_builder.update(chunk)
                        if chunks is not None:
                            chunks.append(chunk)
                if bytes_read != info.file_size:
                    raise XlsxCatalogError(
                        f"part length mismatch for {info.filename}: {bytes_read} != {info.file_size}"
                    )
                raw = b"".join(chunks) if chunks is not None else None
                records.append(XlsxPackagePart(
                    part_name=info.filename,
                    content_type=content_types.get(info.filename),
                    compression=str(info.compress_type),
                    compressed_size=info.compress_size,
                    size=info.file_size,
                    crc32=info.CRC,
                    sha256=digest_builder.hexdigest(),
                    raw_blob=raw,
                ))
            except (zipfile.BadZipFile, OSError, RuntimeError, KeyError, XlsxCatalogError) as exc:
                records.append(XlsxPackagePart(
                    part_name=info.filename,
                    content_type=content_types.get(info.filename),
                    compression=str(info.compress_type),
                    compressed_size=info.compress_size,
                    size=info.file_size,
                    crc32=info.CRC,
                    sha256=None,
                    raw_blob=None,
                    read_status="read_error",
                    read_error=str(exc),
                ))
        return tuple(records)


def _relationship_target(source_part: str, target: str) -> str | None:
    decoded = unquote(target)
    if decoded.startswith("/"):
        resolved = posixpath.normpath(decoded.lstrip("/"))
    else:
        resolved = posixpath.normpath(
            posixpath.join(posixpath.dirname(source_part), decoded)
        )
    if resolved in ("", ".", "..") or resolved.startswith("../") or resolved.startswith("/"):
        return None
    return resolved


def _workbook_and_shared_strings_parts(
    package: zipfile.ZipFile, names: set[str], *, max_xml_size: int
) -> tuple[str, str | None]:
    workbook_part = "xl/workbook.xml"
    shared_part = None
    root_rels = "_rels/.rels"
    if root_rels in names:
        if package.getinfo(root_rels).file_size > max_xml_size:
            raise XlsxCatalogError("package root relationships part exceeds max_xml_size")
        try:
            root = ET.fromstring(package.read(root_rels))
            for node in root:
                if (
                    node.tag.rsplit("}", 1)[-1] == "Relationship"
                    and node.get("Type", "").endswith("/officeDocument")
                    and node.get("TargetMode", "").casefold() != "external"
                ):
                    workbook_part = _relationship_target("", node.get("Target", "")) or workbook_part
                    break
        except (ET.ParseError, KeyError, OSError, RuntimeError):
            pass
    workbook_rels = posixpath.join(
        posixpath.dirname(workbook_part), "_rels",
        posixpath.basename(workbook_part) + ".rels",
    )
    if workbook_rels in names:
        if package.getinfo(workbook_rels).file_size > max_xml_size:
            raise XlsxCatalogError("workbook relationships part exceeds max_xml_size")
        try:
            root = ET.fromstring(package.read(workbook_rels))
            for node in root:
                if (
                    node.tag.rsplit("}", 1)[-1] == "Relationship"
                    and node.get("Type", "").endswith("/sharedStrings")
                    and node.get("TargetMode", "").casefold() != "external"
                ):
                    shared_part = _relationship_target(workbook_part, node.get("Target", ""))
                    break
        except (ET.ParseError, KeyError, OSError, RuntimeError):
            pass
    if shared_part is None and "xl/sharedStrings.xml" in names:
        shared_part = "xl/sharedStrings.xml"
    return workbook_part, shared_part


_SHARED_STRINGS_MEMORY_THRESHOLD = 1 * 1024 * 1024


class _SharedStringLookup:
    """Indexed shared-string lookup backed by memory or a temporary SQLite file."""

    def __init__(
        self,
        *,
        values: list[str] | None = None,
        connection: sqlite3.Connection | None = None,
        temporary_directory: tempfile.TemporaryDirectory | None = None,
        count: int = 0,
    ) -> None:
        self._values = values
        self._connection = connection
        self._temporary_directory = temporary_directory
        self._count = count

    @property
    def storage_mode(self) -> str:
        return "disk" if self._connection is not None else "memory"

    def __len__(self) -> int:
        return self._count

    def __getitem__(self, index: int) -> str:
        if not isinstance(index, int) or isinstance(index, bool):
            raise TypeError("shared string index must be an integer")
        if index < 0 or index >= self._count:
            raise IndexError(index)
        if self._values is not None:
            return self._values[index]
        if self._connection is None:
            raise RuntimeError("shared-string lookup has been closed")
        row = self._connection.execute(
            "SELECT value FROM shared_strings WHERE idx = ?", (index,)
        ).fetchone()
        if row is None:
            raise IndexError(index)
        return row[0]

    def close(self) -> None:
        connection, self._connection = self._connection, None
        if connection is not None:
            connection.close()
        temporary_directory, self._temporary_directory = self._temporary_directory, None
        if temporary_directory is not None:
            temporary_directory.cleanup()
        self._values = None


def _shared_strings(
    package: zipfile.ZipFile,
    names: set[str],
    part: str | None,
    *,
    max_shared_strings_size: int,
) -> _SharedStringLookup:
    if not part or part not in names:
        return _SharedStringLookup(values=[], count=0)
    info = package.getinfo(part)
    if info.file_size > max_shared_strings_size:
        raise XlsxCatalogError(
            "shared strings part exceeds max_shared_strings_size "
            f"({info.file_size} > {max_shared_strings_size} bytes)"
        )

    disk_backed = info.file_size > _SHARED_STRINGS_MEMORY_THRESHOLD
    values: list[str] | None = [] if not disk_backed else None
    temporary_directory = tempfile.TemporaryDirectory(prefix="xlsx-shared-strings-") if disk_backed else None
    connection: sqlite3.Connection | None = None
    count = 0
    batch: list[tuple[int, str]] = []

    try:
        if temporary_directory is not None:
            database_path = os.path.join(temporary_directory.name, "shared-strings.sqlite3")
            connection = sqlite3.connect(database_path)
            connection.execute("PRAGMA journal_mode=OFF")
            connection.execute("PRAGMA synchronous=OFF")
            connection.execute("PRAGMA cache_size=-1024")
            connection.execute(
                "CREATE TABLE shared_strings (idx INTEGER PRIMARY KEY, value TEXT NOT NULL)"
            )

        stack: list[ET.Element] = []
        active_item: ET.Element | None = None
        with package.open(info, "r") as member:
            for event, node in ET.iterparse(member, events=("start", "end")):
                if event == "start":
                    stack.append(node)
                    if node.tag.rsplit("}", 1)[-1] == "si":
                        if active_item is not None:
                            raise XlsxCatalogError("nested shared-string items are invalid")
                        active_item = node
                    continue

                parent = stack[-2] if len(stack) > 1 else None
                if node is active_item:
                    value = "".join(
                        child.text or ""
                        for child in node.iter()
                        if child.tag.rsplit("}", 1)[-1] == "t"
                    )
                    if connection is None:
                        assert values is not None
                        values.append(value)
                    else:
                        batch.append((count, value))
                        if len(batch) >= 512:
                            connection.executemany(
                                "INSERT INTO shared_strings(idx, value) VALUES (?, ?)",
                                batch,
                            )
                            connection.commit()
                            batch.clear()
                    count += 1
                    if parent is not None:
                        parent.remove(node)
                    node.clear()
                    active_item = None
                elif active_item is None:
                    # Drop completed nodes outside an active <si> subtree. The
                    # current rich-text item is kept intact until its end event.
                    if parent is not None:
                        parent.remove(node)
                    node.clear()
                stack.pop()

        if connection is not None and batch:
            connection.executemany(
                "INSERT INTO shared_strings(idx, value) VALUES (?, ?)", batch
            )
            connection.commit()

        return _SharedStringLookup(
            values=values,
            connection=connection,
            temporary_directory=temporary_directory,
            count=count,
        )
    except XlsxCatalogError:
        if connection is not None:
            connection.close()
        if temporary_directory is not None:
            temporary_directory.cleanup()
        raise
    except (ET.ParseError, sqlite3.Error, KeyError, OSError, RuntimeError, zipfile.BadZipFile) as exc:
        if connection is not None:
            connection.close()
        if temporary_directory is not None:
            temporary_directory.cleanup()
        raise XlsxCatalogError("invalid or unreadable sharedStrings.xml") from exc


_CELL_REFERENCE_RE = re.compile(r"^([A-Za-z]{1,3})([1-9][0-9]*)$")


def _cell_coordinates(reference: str) -> tuple[int, int]:
    match = _CELL_REFERENCE_RE.fullmatch(reference)
    if match is None:
        raise XlsxCatalogError(f"invalid cell reference: {reference!r}")
    letters, row_text = match.groups()
    column = 0
    for char in letters.upper():
        column = column * 26 + ord(char) - 64
    row = int(row_text)
    if row > 1_048_576 or column > 16_384:
        raise XlsxCatalogError(f"cell reference exceeds XLSX grid limits: {reference!r}")
    return row, column


def iter_xlsx_cells(
    source,
    sheets=None,
    *,
    max_entries: int = 100_000,
    max_total_uncompressed: int = 512 * 1024 * 1024,
    max_xml_size: int = 16 * 1024 * 1024,
    max_worksheet_xml_size: int | None = None,
    max_shared_strings_size: int | None = None,
) -> Iterator[XlsxCellRecord]:
    """Yield physical worksheet cells without materializing worksheet XML or all rows.

    Each worksheet part is parsed incrementally with ElementTree iterparse.
    Completed cell/row elements are cleared as soon as their values have been
    copied into immutable records. max_worksheet_xml_size (None uses the total
    uncompressed package budget) limits worksheet XML. max_xml_size applies to
    workbook/relationship metadata; shared strings have a separate size cap and
    are indexed on disk when they exceed the bounded in-memory threshold.
    """
    from .manifest import read_xlsx_manifest

    if not isinstance(max_xml_size, int) or isinstance(max_xml_size, bool) or max_xml_size < 1:
        raise ValueError("max_xml_size must be a positive integer")
    worksheet_xml_limit = max_total_uncompressed if max_worksheet_xml_size is None else max_worksheet_xml_size
    if not isinstance(worksheet_xml_limit, int) or isinstance(worksheet_xml_limit, bool) or worksheet_xml_limit < 1:
        raise ValueError("max_worksheet_xml_size must be a positive integer or None")
    shared_strings_limit = (
        max_total_uncompressed
        if max_shared_strings_size is None
        else max_shared_strings_size
    )
    if (
        not isinstance(shared_strings_limit, int)
        or isinstance(shared_strings_limit, bool)
        or shared_strings_limit < 1
    ):
        raise ValueError("max_shared_strings_size must be a positive integer or None")
    if sheets is None:
        sheets = read_xlsx_manifest(
            _zip_source(source),
            max_entries=max_entries,
            max_total_uncompressed=max_total_uncompressed,
            max_xml_size=max_xml_size,
            max_worksheet_xml_size=max_worksheet_xml_size,
        ).sheets

    with _open_zip(source) as package:
        infos, names, _ = _validate_package(package, max_entries, max_total_uncompressed)
        info_by_name = {item.filename: item for item in infos}
        _, shared_strings_part = _workbook_and_shared_strings_parts(
            package, names, max_xml_size=max_xml_size
        )
        strings = _shared_strings(
            package, names, shared_strings_part,
            max_shared_strings_size=shared_strings_limit,
        )
        try:
            for sheet in sheets:
                info = info_by_name.get(sheet.part_name)
                if info is None:
                    raise XlsxCatalogError(f"worksheet part missing: {sheet.part_name}")
                if info.file_size > worksheet_xml_limit:
                    raise XlsxCatalogError(
                        f"worksheet XML exceeds max_worksheet_xml_size: {sheet.part_name} "
                        f"({info.file_size} > {worksheet_xml_limit} bytes)"
                    )
                sheet_data = None
                try:
                    with package.open(info, "r") as member:
                        for event, node in ET.iterparse(member, events=("start", "end")):
                            tag = node.tag.rsplit("}", 1)[-1]
                            if event == "start":
                                if tag == "sheetData":
                                    sheet_data = node
                                continue

                            if tag == "c":
                                reference = node.get("r")
                                if not reference:
                                    node.clear()
                                    continue
                                if reference:
                                    row, column = _cell_coordinates(reference)
                                    formula_node = next(
                                        (child for child in node
                                         if child.tag.rsplit("}", 1)[-1] == "f"),
                                        None,
                                    )
                                    value_node = next(
                                        (child for child in node
                                         if child.tag.rsplit("}", 1)[-1] == "v"),
                                        None,
                                    )
                                    inline_node = next(
                                        (child for child in node
                                         if child.tag.rsplit("}", 1)[-1] == "is"),
                                        None,
                                    )
                                    cell_type = node.get("t")
                                    style_raw = node.get("s")
                                    try:
                                        style_id = int(style_raw) if style_raw is not None else None
                                    except ValueError:
                                        style_id = None
                                    value_raw = value_node.text if value_node is not None else None
                                    value_text = None
                                    shared_index = None
                                    if cell_type == "s" and value_raw is not None:
                                        try:
                                            shared_index = int(value_raw)
                                            if 0 <= shared_index < len(strings):
                                                value_text = strings[shared_index]
                                        except ValueError:
                                            pass
                                    elif inline_node is not None:
                                        value_text = "".join(
                                            child.text or "" for child in inline_node.iter()
                                            if child.tag.rsplit("}", 1)[-1] == "t"
                                        )
                                    elif cell_type in ("str", "e", "b"):
                                        value_text = value_raw

                                    record = XlsxCellRecord(
                                        sheet_index=sheet.index,
                                        sheet_name=sheet.name,
                                        sheet_part=sheet.part_name,
                                        cell_ref=reference,
                                        row=row,
                                        column=column,
                                        cell_type=cell_type,
                                        style_id=style_id,
                                        formula=formula_node.text if formula_node is not None else None,
                                        formula_attributes=(
                                            dict(formula_node.attrib) if formula_node is not None else {}
                                        ),
                                        has_formula=formula_node is not None,
                                        value_raw=value_raw,
                                        value_text=value_text,
                                        shared_string_index=shared_index,
                                        has_inline_string=inline_node is not None,
                                    )
                                    node.clear()
                                    yield record
                                    continue

                            if tag == "row":
                                node.clear()
                                # Remove references to all processed rows from the
                                # worksheet's sheetData parent to keep memory bounded
                                # by the current row rather than the complete sheet.
                                if sheet_data is not None:
                                    sheet_data.clear()
                            elif tag == "sheetData":
                                node.clear()
                except XlsxCatalogError:
                    raise
                except (ET.ParseError, KeyError, OSError, RuntimeError, zipfile.BadZipFile) as exc:
                    raise XlsxCatalogError(f"invalid worksheet XML: {sheet.part_name}") from exc
        finally:
            strings.close()


def read_xlsx_cells(
    source,
    sheets=None,
    *,
    max_entries: int = 100_000,
    max_total_uncompressed: int = 512 * 1024 * 1024,
    max_xml_size: int = 16 * 1024 * 1024,
    max_worksheet_xml_size: int | None = None,
    max_shared_strings_size: int | None = None,
) -> tuple[XlsxCellRecord, ...]:
    """Return a sorted tuple of physically serialized worksheet cell records.

    Use iter_xlsx_cells() when the caller can consume records incrementally and
    wants to avoid retaining the entire cell catalog in memory.
    """
    records = tuple(iter_xlsx_cells(
        source,
        sheets,
        max_entries=max_entries,
        max_total_uncompressed=max_total_uncompressed,
        max_xml_size=max_xml_size,
        max_worksheet_xml_size=max_worksheet_xml_size,
        max_shared_strings_size=max_shared_strings_size,
    ))
    return tuple(sorted(records, key=lambda item: (item.sheet_index, item.row, item.column)))



@dataclass(frozen=True)
class XlsxStructureRecord:
    """Queryable worksheet/workbook XML structure outside individual cells."""

    source_part: str
    sheet_index: int | None
    sheet_name: str | None
    ordinal: int
    element_path: str
    element_name: str
    attributes: dict[str, str] = field(default_factory=dict)
    text: str | None = None
    relationship_id: str | None = None
    relationship_target: str | None = None
    relationship_external: bool | None = None


def iter_xlsx_structures(
    source,
    *,
    max_entries: int = 100_000,
    max_total_uncompressed: int = 512 * 1024 * 1024,
    max_xml_size: int = 16 * 1024 * 1024,
    max_worksheet_xml_size: int | None = None,
    max_shared_strings_size: int | None = None,
    max_elements: int = 1_000_000,
    max_total_elements: int = 2_000_000,
) -> Iterator[XlsxStructureRecord]:
    """Yield XML structure records incrementally, without building a full XML tree.

    Records are yielded when their closing tags are encountered (post-order).
    Their ordinal field retains the original pre-order position within each
    package part. The compatibility read_xlsx_structures() wrapper sorts by
    that ordinal and returns the historical tuple form.

    Cell elements themselves are excluded, as are formula/value nodes. Rich
    text, inline strings, extension lists and other non-cell XML structures
    remain represented. Worksheet parts use max_worksheet_xml_size (None uses
    the total package budget); other XML parts use max_xml_size. Nodes are
    cleared as they complete.
    """
    from .manifest import read_xlsx_manifest

    if not isinstance(max_xml_size, int) or isinstance(max_xml_size, bool) or max_xml_size < 1:
        raise ValueError("max_xml_size must be a positive integer")
    worksheet_xml_limit = max_total_uncompressed if max_worksheet_xml_size is None else max_worksheet_xml_size
    if not isinstance(worksheet_xml_limit, int) or isinstance(worksheet_xml_limit, bool) or worksheet_xml_limit < 1:
        raise ValueError("max_worksheet_xml_size must be a positive integer or None")
    shared_strings_limit = (
        max_total_uncompressed
        if max_shared_strings_size is None
        else max_shared_strings_size
    )
    if (
        not isinstance(shared_strings_limit, int)
        or isinstance(shared_strings_limit, bool)
        or shared_strings_limit < 1
    ):
        raise ValueError("max_shared_strings_size must be a positive integer or None")
    if not isinstance(max_elements, int) or isinstance(max_elements, bool) or max_elements < 1:
        raise ValueError("max_elements must be a positive integer")
    if not isinstance(max_total_elements, int) or isinstance(max_total_elements, bool) or max_total_elements < 1:
        raise ValueError("max_total_elements must be a positive integer")

    manifest = read_xlsx_manifest(
        _zip_source(source),
        max_entries=max_entries,
        max_total_uncompressed=max_total_uncompressed,
        max_xml_size=max_xml_size,
        max_worksheet_xml_size=max_worksheet_xml_size,
    )
    sheet_by_part = {sheet.part_name: sheet for sheet in manifest.sheets}

    with _open_zip(source) as package:
        infos, names, _ = _validate_package(package, max_entries, max_total_uncompressed)
        _, shared_strings_part = _workbook_and_shared_strings_parts(
            package, names, max_xml_size=max_xml_size
        )
        xml_parts = [
            info for info in infos
            if not info.is_dir()
            and info.filename.lower().endswith((".xml", ".vml"))
            and "/_rels/" not in info.filename
        ]
        total_elements = 0
        for info in xml_parts:
            sheet = sheet_by_part.get(info.filename)
            sheet_index = sheet.index if sheet else None
            sheet_name = sheet.name if sheet else None

            if total_elements >= max_total_elements:
                yield XlsxStructureRecord(
                    source_part=info.filename,
                    sheet_index=sheet_index,
                    sheet_name=sheet_name,
                    ordinal=1,
                    element_path="__catalog__",
                    element_name="xml_structure_total_limit_reached",
                    attributes={"max_total_elements": str(max_total_elements)},
                    text="Aggregate XML structure catalog limit reached",
                )
                continue
            if info.filename == shared_strings_part:
                part_size_limit = shared_strings_limit
                limit_name = "max_shared_strings_size"
            elif sheet is not None:
                part_size_limit = worksheet_xml_limit
                limit_name = "max_worksheet_xml_size"
            else:
                part_size_limit = max_xml_size
                limit_name = "max_xml_size"
            if info.file_size > part_size_limit:
                yield XlsxStructureRecord(
                    source_part=info.filename,
                    sheet_index=sheet_index,
                    sheet_name=sheet_name,
                    ordinal=1,
                    element_path="__catalog__",
                    element_name="xml_part_skipped_size_limit",
                    attributes={"size_bytes": str(info.file_size), limit_name: str(part_size_limit)},
                    text=f"XML part exceeds {limit_name}",
                )
                continue

            rels_name = posixpath.join(
                posixpath.dirname(info.filename), "_rels",
                posixpath.basename(info.filename) + ".rels",
            )
            relationships: dict[str, tuple[str | None, bool]] = {}
            if rels_name in names and package.getinfo(rels_name).file_size <= max_xml_size:
                try:
                    rel_root = ET.fromstring(package.read(rels_name))
                    for relationship in rel_root:
                        if relationship.tag.rsplit("}", 1)[-1] != "Relationship":
                            continue
                        rel_id = relationship.get("Id")
                        if not rel_id:
                            continue
                        external = relationship.get("TargetMode", "").casefold() == "external"
                        target = relationship.get("Target", "")
                        resolved = target if external else _relationship_target(info.filename, target)
                        relationships[rel_id] = (resolved, external)
                except (ET.ParseError, KeyError, OSError, RuntimeError):
                    pass

            ordinal = 0
            visited = 0
            per_part_limit = min(max_elements, max_total_elements - total_elements)
            truncated = False
            stack: list[dict[str, Any]] = []
            try:
                with package.open(info, "r") as member:
                    for event, node in ET.iterparse(member, events=("start", "end")):
                        element_name = node.tag.rsplit("}", 1)[-1]
                        if event == "start":
                            parent = stack[-1] if stack else None
                            skip = bool(parent and parent["skip"])
                            if parent and parent["is_cell"] and element_name in {"f", "v"}:
                                skip = True

                            if parent:
                                parent_path = parent["path"]
                                if not skip:
                                    counts = parent["sibling_counts"]
                                    counts[element_name] = counts.get(element_name, 0) + 1
                                    sibling_index = counts[element_name]
                                else:
                                    sibling_index = 1
                            else:
                                parent_path = ""
                                sibling_index = 1

                            is_cell = element_name == "c" and not skip
                            if is_cell:
                                path = (
                                    f"{parent_path}/c[@r={node.get('r', '')}]"
                                    if parent_path else f"c[@r={node.get('r', '')}]"
                                )
                                should_record = False
                                node_ordinal = ordinal
                            elif not skip:
                                segment = element_name
                                if sibling_index > 1:
                                    segment = f"{segment}[{sibling_index}]"
                                path = f"{parent_path}/{segment}" if parent_path else segment
                                if visited < per_part_limit:
                                    visited += 1
                                    ordinal += 1
                                    node_ordinal = ordinal
                                    should_record = True
                                else:
                                    node_ordinal = ordinal + 1
                                    should_record = False
                                    truncated = True
                            else:
                                path = parent_path
                                node_ordinal = ordinal
                                should_record = False

                            stack.append({
                                "element": node,
                                "element_name": element_name,
                                "path": path,
                                "is_cell": is_cell,
                                "skip": skip,
                                "sibling_counts": {},
                                "should_record": should_record,
                                "ordinal": node_ordinal,
                            })
                            continue

                        frame = stack.pop()
                        record = None
                        if frame["should_record"]:
                            attributes = dict(node.attrib)
                            relation_id = next(
                                (value for key, value in attributes.items()
                                 if key.rsplit("}", 1)[-1] == "id"),
                                None,
                            )
                            relation_target = None
                            relation_external = None
                            if relation_id and relation_id in relationships:
                                relation_target, relation_external = relationships[relation_id]
                            text_value = node.text if node.text and node.text.strip() else None
                            if text_value is not None and len(text_value) > 4096:
                                text_value = text_value[:4096]
                            record = XlsxStructureRecord(
                                source_part=info.filename,
                                sheet_index=sheet_index,
                                sheet_name=sheet_name,
                                ordinal=frame["ordinal"],
                                element_path=frame["path"],
                                element_name=frame["element_name"],
                                attributes=attributes,
                                text=text_value,
                                relationship_id=relation_id,
                                relationship_target=relation_target,
                                relationship_external=relation_external,
                            )

                        # Drop completed children from their open parent.
                        # ElementTree.clear() on the parent would also erase
                        # its attributes/text before that parent's own end event,
                        # so delete only its child list. This bounds sibling-heavy
                        # elements (sharedStrings, drawings, comments, etc.) while
                        # preserving the parent's metadata for its own record.
                        if stack:
                            parent_element = stack[-1]["element"]
                            del parent_element[:]
                        node.clear()

                        if record is not None:
                            yield record

            except (ET.ParseError, KeyError, OSError, RuntimeError, zipfile.BadZipFile) as exc:
                yield XlsxStructureRecord(
                    source_part=info.filename,
                    sheet_index=sheet_index,
                    sheet_name=sheet_name,
                    ordinal=ordinal + 1,
                    element_path="__catalog__",
                    element_name="xml_part_parse_error",
                    attributes={},
                    text=str(exc)[:2048],
                )
                total_elements += visited
                continue

            total_elements += visited
            if truncated:
                yield XlsxStructureRecord(
                    source_part=info.filename,
                    sheet_index=sheet_index,
                    sheet_name=sheet_name,
                    ordinal=ordinal + 1,
                    element_path="__catalog__",
                    element_name="xml_structure_catalog_truncated",
                    attributes={"max_elements": str(max_elements)},
                    text="XML structure catalog reached max_elements",
                )


def read_xlsx_structures(
    source,
    *,
    max_entries: int = 100_000,
    max_total_uncompressed: int = 512 * 1024 * 1024,
    max_xml_size: int = 16 * 1024 * 1024,
    max_worksheet_xml_size: int | None = None,
    max_shared_strings_size: int | None = None,
    max_elements: int = 1_000_000,
    max_total_elements: int = 2_000_000,
) -> tuple[XlsxStructureRecord, ...]:
    """Return XML structure records in original package/pre-order order.

    Use iter_xlsx_structures() to consume the same records incrementally.
    """
    with _open_zip(source) as package:
        infos, _, _ = _validate_package(package, max_entries, max_total_uncompressed)
    part_order = {
        info.filename: index
        for index, info in enumerate(
            (item for item in infos if not item.is_dir()
             and item.filename.lower().endswith((".xml", ".vml"))
             and "/_rels/" not in item.filename)
        )
    }
    records = tuple(iter_xlsx_structures(
        source,
        max_entries=max_entries,
        max_total_uncompressed=max_total_uncompressed,
        max_xml_size=max_xml_size,
        max_worksheet_xml_size=max_worksheet_xml_size,
        max_shared_strings_size=max_shared_strings_size,
        max_elements=max_elements,
        max_total_elements=max_total_elements,
    ))
    return tuple(sorted(
        records,
        key=lambda item: (part_order.get(item.source_part, len(part_order)), item.ordinal),
    ))


@dataclass(frozen=True)
class XlsxRelationshipRecord:
    """One Open Packaging Conventions relationship."""
    relationship_part: str
    source_part: str
    relationship_id: str
    relationship_type: str
    target: str
    target_mode: str | None
    is_external: bool
    resolved_target: str | None
    read_status: str = "read"
    read_error: str | None = None


def read_xlsx_relationships(
    source,
    *,
    max_entries: int = 100_000,
    max_total_uncompressed: int = 512 * 1024 * 1024,
    max_xml_size: int = 16 * 1024 * 1024,
) -> tuple[XlsxRelationshipRecord, ...]:
    """Catalog all OPC Relationships parts, including external and orphan links."""
    if not isinstance(max_xml_size, int) or isinstance(max_xml_size, bool) or max_xml_size < 1:
        raise ValueError("max_xml_size must be a positive integer")
    with _open_zip(source) as package:
        infos, names, _ = _validate_package(package, max_entries, max_total_uncompressed)
        records = []
        for info in infos:
            if info.is_dir() or not info.filename.endswith(".rels"):
                continue
            relationship_part = info.filename
            if relationship_part == "_rels/.rels":
                source_part = ""
            else:
                marker = "/_rels/"
                if marker not in relationship_part or not relationship_part.endswith(".rels"):
                    continue
                prefix, tail = relationship_part.split(marker, 1)
                source_part = posixpath.join(prefix, tail[:-5])
            if info.file_size > max_xml_size:
                records.append(XlsxRelationshipRecord(
                    relationship_part, source_part, "", "", "", None, False, None,
                    read_status="skipped_size_limit",
                    read_error=f"relationships part exceeds max_xml_size ({info.file_size} > {max_xml_size})",
                ))
                continue
            try:
                root = ET.fromstring(package.read(info))
            except (ET.ParseError, KeyError, OSError, RuntimeError) as exc:
                records.append(XlsxRelationshipRecord(
                    relationship_part, source_part, "", "", "", None, False, None,
                    read_status="parse_error", read_error=str(exc)[:2048],
                ))
                continue
            seen_ids: set[str] = set()
            for node in root:
                if node.tag.rsplit("}", 1)[-1] != "Relationship":
                    continue
                relationship_id = node.get("Id")
                target = node.get("Target")
                relationship_type = node.get("Type")
                target_mode = node.get("TargetMode")
                if not relationship_id or target is None or not relationship_type:
                    records.append(XlsxRelationshipRecord(
                        relationship_part, source_part,
                        relationship_id or "", relationship_type or "", target or "",
                        target_mode, False, None,
                        read_status="malformed_relationship",
                        read_error="Relationship is missing Id, Type, or Target",
                    ))
                    continue
                if relationship_id in seen_ids:
                    records.append(XlsxRelationshipRecord(
                        relationship_part, source_part, relationship_id,
                        relationship_type, target, target_mode,
                        (target_mode or "").casefold() == "external",
                        None,
                        read_status="duplicate_relationship_id",
                        read_error=f"duplicate Relationship Id {relationship_id!r} in {relationship_part}",
                    ))
                    continue
                seen_ids.add(relationship_id)
                mode = (target_mode or "internal").casefold()
                external = mode == "external"
                if mode not in {"internal", "external"}:
                    records.append(XlsxRelationshipRecord(
                        relationship_part, source_part, relationship_id,
                        relationship_type, target, target_mode, False, None,
                        read_status="invalid_target_mode",
                        read_error=f"unsupported TargetMode {target_mode!r}",
                    ))
                    continue
                resolved = target if external else _relationship_target(source_part, target)
                if external:
                    status = "read"
                    error = None
                elif resolved is None:
                    status = "invalid_target"
                    error = "internal relationship target escapes or is invalid for its source part"
                elif resolved not in names:
                    status = "missing_target"
                    error = f"internal relationship target part does not exist: {resolved}"
                else:
                    status = "read"
                    error = None
                records.append(XlsxRelationshipRecord(
                    relationship_part=relationship_part,
                    source_part=source_part,
                    relationship_id=relationship_id,
                    relationship_type=relationship_type,
                    target=target,
                    target_mode=target_mode,
                    is_external=external,
                    resolved_target=resolved,
                    read_status=status,
                    read_error=error,
                ))
        return tuple(records)
