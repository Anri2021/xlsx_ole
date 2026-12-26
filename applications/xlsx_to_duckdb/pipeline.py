"""Application pipeline: extract XLSX OLE objects, make a linked workbook, and build DuckDB.

This layer is intentionally separate from the reusable olecore library. It
orchestrates the library API and implements the concrete OLE_XXXX + CSV +
attachments-folder workflow used by the command-line application.
"""
from __future__ import annotations

import csv
import hashlib
import io
import json
import os
import posixpath
import re
import tempfile
import zipfile
import xml.etree.ElementTree as ET
from collections import defaultdict
from dataclasses import asdict, dataclass
from pathlib import Path, PurePosixPath
from typing import Any
from urllib.parse import quote
from types import SimpleNamespace

from xlsxduckdb import convert_xlsx_to_duckdb
from xlsxopc import read_xlsx_manifest


_PACKAGE_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
_DOCUMENT_REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_HYPERLINK_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink"
_XML_NS = "http://www.w3.org/XML/1998/namespace"
_TOKEN_RE = re.compile(r"^OLE_[0-9]{4,}$")
_CSV_FIELDS = [
    "id", "link_id", "unique_prefix", "subfolder", "rel_path",
    "sheet_idx", "sheet_name", "r", "c", "row_off", "col_off", "ord",
    "file_name_text", "file_name_emf", "display_name", "ext",
    "declared_ext", "magic_ext", "format_id", "extractor",
    "payload_status", "parser_status", "prog_id", "relationship_type",
    "source_entry", "icon_entry", "external_target", "is_external",
    "data_size", "data_sha256", "raw_size", "raw_sha256", "read_error",
]


@dataclass(frozen=True)
class ApplicationReport:
    source_xlsx: str
    output_directory: str
    fixed_xlsx: str
    ole_map_csv: str
    attachments_directory: str
    duckdb_file: str
    attachment_count: int
    exported_payload_count: int
    external_reference_count: int
    unplaced_object_count: int
    cell_link_count: int
    rewritten_worksheet_count: int
    removed_package_part_count: int
    source_sha256: str
    conversion_complete: bool
    incomplete_reasons: tuple[str, ...]
    verification_error_count: int
    verification_errors: tuple[str, ...]
    duckdb_report: dict[str, Any]


def _local(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def _attr_by_local(node, name: str) -> str | None:
    return next((value for key, value in node.attrib.items() if _local(key) == name), None)


def _register_original_namespaces(raw: bytes) -> None:
    try:
        for _, namespace in ET.iterparse(io.BytesIO(raw), events=("start-ns",)):
            prefix, uri = namespace
            if prefix not in ("xml", "xmlns"):
                try:
                    ET.register_namespace(prefix or "", uri)
                except ValueError:
                    # ElementTree reserves ns<number> prefixes for its own
                    # namespace allocator. Serialization still keeps the URI.
                    continue
    except ET.ParseError:
        return


def _parse_xml(raw: bytes):
    _register_original_namespaces(raw)
    parser = ET.XMLParser(target=ET.TreeBuilder(insert_comments=True, insert_pis=True))
    return ET.fromstring(raw, parser=parser)


def _serialize_xml(root, original_raw: bytes | None = None) -> bytes:
    """Serialize edited XML while retaining unused namespace declarations.

    OOXML's mc:Ignorable attribute may name prefixes not otherwise referenced
    by element tags. ElementTree drops unused declarations unless restored.
    """
    serialized = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    if not original_raw:
        return serialized
    declaration_end = original_raw.find(b"?>")
    root_start = original_raw.find(b"<", declaration_end + 2 if declaration_end >= 0 else 0)
    root_end = original_raw.find(b">", root_start)
    output_decl_end = serialized.find(b"?>")
    output_root_start = serialized.find(b"<", output_decl_end + 2 if output_decl_end >= 0 else 0)
    output_root_end = serialized.find(b">", output_root_start)
    if min(root_start, root_end, output_root_start, output_root_end) < 0:
        return serialized
    original_start_tag = original_raw[root_start:root_end]
    output_start_tag = serialized[output_root_start:output_root_end]
    declarations = re.findall(rb'xmlns(?::[A-Za-z_][A-Za-z0-9_.-]*)?="[^"]+"', original_start_tag)
    missing = []
    for declaration in declarations:
        name = declaration.split(b"=", 1)[0]
        if name + b"=" not in output_start_tag:
            missing.append(declaration)
    if not missing:
        return serialized
    insertion = b" " + b" ".join(missing)
    return serialized[:output_root_end] + insertion + serialized[output_root_end:]


def _rels_part(source_part: str) -> str:
    if not source_part:
        return "_rels/.rels"
    directory, filename = posixpath.split(source_part)
    return posixpath.join(directory, "_rels", filename + ".rels")


def _source_part_from_rels(rels_name: str) -> str | None:
    if rels_name == "_rels/.rels":
        return ""
    marker = "/_rels/"
    if marker not in rels_name:
        return None
    prefix, tail = rels_name.split(marker, 1)
    if not tail.endswith(".rels"):
        return None
    return posixpath.join(prefix, tail[:-5])


def _resolve_target(source_part: str, target: str) -> str | None:
    if not target or "\\" in target:
        return None
    if target.startswith("/"):
        resolved = posixpath.normpath(target.lstrip("/"))
    else:
        resolved = posixpath.normpath(
            posixpath.join(posixpath.dirname(source_part), target)
        )
    if resolved in ("", ".", "..") or resolved.startswith("../") or resolved.startswith("/"):
        return None
    return resolved


def _relationship_rows(root):
    rows = {}
    if root is None:
        return rows
    for node in root:
        if _local(node.tag) != "Relationship":
            continue
        rel_id = node.get("Id")
        if rel_id:
            rows[rel_id] = node
    return rows


def _ensure_relationship_root(data: bytes | None):
    if data:
        return _parse_xml(data)
    return ET.Element(f"{{{_PACKAGE_REL_NS}}}Relationships")


def _next_relationship_id(root) -> str:
    used = set(_relationship_rows(root))
    index = 1
    while f"rId{index}" in used:
        index += 1
    return f"rId{index}"


def _shape_key(value: str | None) -> str | None:
    if not value:
        return None
    digits = "".join(ch for ch in value if ch.isdigit())
    return str(int(digits)) if digits else value.casefold()


def _column_letters(column: int) -> str:
    result = ""
    while column:
        column, remainder = divmod(column - 1, 26)
        result = chr(65 + remainder) + result
    return result


def _cell_ref(row: int, column: int) -> str:
    return f"{_column_letters(column)}{row}"


def _shared_string_values(entries: dict[str, bytes]) -> list[str]:
    raw = entries.get("xl/sharedStrings.xml")
    if raw is None:
        return []
    root = _parse_xml(raw)
    return [
        "".join(
            child.text or "" for child in item.iter()
            if _local(child.tag) == "t"
        )
        for item in root if _local(item.tag) == "si"
    ]


def _cell_text(cell, shared_strings: list[str]) -> str:
    cell_type = cell.get("t")
    formula = next((n for n in cell if _local(n.tag) == "f"), None)
    if formula is not None:
        # Formulas are kept intact in the transformed workbook. Their cell
        # hyperlink carries the attachment ID; formula text is never replaced.
        return ""
    value = next((n for n in cell if _local(n.tag) == "v"), None)
    inline = next((n for n in cell if _local(n.tag) == "is"), None)
    if cell_type == "s" and value is not None and value.text is not None:
        try:
            index = int(value.text)
            return shared_strings[index] if 0 <= index < len(shared_strings) else value.text
        except ValueError:
            return value.text
    if inline is not None:
        return "".join(n.text or "" for n in inline.iter() if _local(n.tag) == "t")
    if value is not None and value.text is not None:
        if cell_type == "b":
            return "TRUE" if value.text == "1" else "FALSE" if value.text == "0" else value.text
        return value.text
    return ""


def _find_or_create_row(sheet_data, row_number: int):
    for row in sheet_data:
        if _local(row.tag) == "row" and row.get("r") == str(row_number):
            return row
    row = ET.Element(f"{{{_MAIN_NS}}}row", {"r": str(row_number)})
    rows = [item for item in sheet_data if _local(item.tag) == "row"]
    insert_at = len(sheet_data)
    for index, existing in enumerate(sheet_data):
        if _local(existing.tag) == "row":
            try:
                if int(existing.get("r", "0")) > row_number:
                    insert_at = index
                    break
            except ValueError:
                continue
    sheet_data.insert(insert_at, row)
    return row


def _find_or_create_cell(row_node, reference: str, column: int):
    for cell in row_node:
        if _local(cell.tag) == "c" and cell.get("r") == reference:
            return cell
    cell = ET.Element(f"{{{_MAIN_NS}}}c", {"r": reference})
    insert_at = len(row_node)
    for index, existing in enumerate(row_node):
        if _local(existing.tag) != "c":
            continue
        existing_ref = existing.get("r", "")
        letters = "".join(ch for ch in existing_ref if ch.isalpha())
        existing_column = 0
        for ch in letters.upper():
            existing_column = existing_column * 26 + ord(ch) - 64
        if existing_column > column:
            insert_at = index
            break
    row_node.insert(insert_at, cell)
    return cell


def _add_inline_tokens(cell, tokens: list[str], shared_strings: list[str]) -> None:
    """Show OLE identifiers in text/blank cells without changing typed values.

    Formula, numeric, boolean, date and error cells retain their original XML
    value and type. The hyperlink tooltip/display still identifies attachments
    in those cells. For text and empty cells, identifiers are appended as an
    inline string. Unknown extension children are left untouched.
    """
    formula = next((n for n in cell if _local(n.tag) == "f"), None)
    if formula is not None:
        return

    cell_type = cell.get("t")
    value_node = next((n for n in cell if _local(n.tag) == "v"), None)
    inline_node = next((n for n in cell if _local(n.tag) == "is"), None)
    if value_node is not None and value_node.text is not None and cell_type not in {"s", "str"}:
        # No explicit string type means numeric; b/e/d are also typed values.
        return
    if cell_type not in {None, "s", "str", "inlineStr"}:
        return

    original = _cell_text(cell, shared_strings)
    text = "\n".join(([original] if original else []) + tokens)

    for child in list(cell):
        if _local(child.tag) in {"v", "is"}:
            cell.remove(child)
    cell.set("t", "inlineStr")
    inline = ET.Element(f"{{{_MAIN_NS}}}is")
    text_node = ET.SubElement(inline, f"{{{_MAIN_NS}}}t")
    text_node.set(f"{{{_XML_NS}}}space", "preserve")
    text_node.text = text
    # Preserve extLst and any other extension child nodes in their original
    # relative order by inserting the new inline string before extLst.
    ext_index = next(
        (index for index, item in enumerate(list(cell)) if _local(item.tag) == "extLst"),
        len(cell),
    )
    cell.insert(ext_index, inline)


def _remove_ole_nodes(sheet_root) -> tuple[set[str], set[str]]:
    remove_relationship_ids = set()
    icon_relationship_ids = set()
    parents = {child: parent for parent in sheet_root.iter() for child in parent}
    ole_nodes = [node for node in sheet_root.iter() if _local(node.tag) == "oleObject"]
    for node in ole_nodes:
        relation_id = _attr_by_local(node, "id")
        if relation_id:
            remove_relationship_ids.add(relation_id)
        object_properties = next(
            (child for child in node.iter() if _local(child.tag) == "objectPr"),
            None,
        )
        if object_properties is not None:
            icon_id = _attr_by_local(object_properties, "id")
            if icon_id:
                icon_relationship_ids.add(icon_id)
        parent = parents.get(node)
        if parent is not None:
            parent.remove(node)

    # Remove now-empty oleObjects/AlternateContent containers, but leave
    # unrelated extension markup and fallback content intact.
    changed = True
    while changed:
        changed = False
        for node in list(sheet_root.iter()):
            if _local(node.tag) not in {"oleObjects", "Choice", "Fallback", "AlternateContent"}:
                continue
            if not list(node) and node is not sheet_root:
                parent = parents.get(node)
                if parent is not None:
                    parent.remove(node)
                    changed = True
    return remove_relationship_ids, icon_relationship_ids


def _remove_shapes_from_part(raw: bytes, shape_ids: set[str], part_type: str) -> bytes | None:
    if not raw or not shape_ids:
        return None
    root = _parse_xml(raw)
    parents = {child: parent for parent in root.iter() for child in parent}
    remove_nodes = []
    if part_type == "drawing":
        for node in root.iter():
            if _local(node.tag) != "graphicFrame":
                continue
            non_visual = next(
                (child for child in node.iter() if _local(child.tag) == "cNvPr"),
                None,
            )
            key = _shape_key(non_visual.get("id") if non_visual is not None else None)
            if key not in shape_ids:
                continue
            current = node
            parent = parents.get(current)
            while parent is not None and parent is not root:
                current, parent = parent, parents.get(parent)
            if parent is root:
                remove_nodes.append(current)
    elif part_type == "vmlDrawing":
        for node in root.iter():
            if _local(node.tag) == "shape" and _shape_key(node.get("id")) in shape_ids:
                remove_nodes.append(node)
    removed = set()
    for node in remove_nodes:
        if node in removed:
            continue
        parent = parents.get(node)
        if parent is not None:
            parent.remove(node)
            removed.add(node)
    return _serialize_xml(root, raw) if removed else None


def _insert_hyperlinks(sheet_root, sheet_data, links, shared_strings, relationship_root):
    hyperlinks = next(
        (node for node in sheet_root if _local(node.tag) == "hyperlinks"),
        None,
    )
    if hyperlinks is None:
        hyperlinks = ET.Element(f"{{{_MAIN_NS}}}hyperlinks")
        before = {
            "printOptions", "pageMargins", "pageSetup", "headerFooter",
            "rowBreaks", "colBreaks", "customProperties", "cellWatches",
            "ignoredErrors", "smartTags", "drawing", "legacyDrawing",
            "legacyDrawingHF", "picture", "oleObjects", "extLst",
        }
        index = next(
            (i for i, node in enumerate(sheet_root) if _local(node.tag) in before),
            len(sheet_root),
        )
        sheet_root.insert(index, hyperlinks)

    for reference, item in sorted(links.items()):
        if not item.get("target"):
            continue
        for previous in list(hyperlinks):
            if previous.get("ref") == reference:
                hyperlinks.remove(previous)
        rel_id = _next_relationship_id(relationship_root)
        relationship = ET.SubElement(
            relationship_root,
            f"{{{_PACKAGE_REL_NS}}}Relationship",
            {
                "Id": rel_id,
                "Type": _HYPERLINK_REL,
                "Target": item["target"],
                "TargetMode": "External",
            },
        )
        tokens = item["tokens"]
        tooltip = "Attachments: " + ", ".join(tokens)
        ET.SubElement(
            hyperlinks,
            f"{{{_MAIN_NS}}}hyperlink",
            {
                "ref": reference,
                f"{{{_DOCUMENT_REL_NS}}}id": rel_id,
                "display": tokens[0] if len(tokens) == 1 else f"{tokens[0]} (+{len(tokens)-1})",
                "tooltip": tooltip,
            },
        )
        row_node = _find_or_create_row(sheet_data, item["row"])
        cell = _find_or_create_cell(row_node, reference, item["column"])
        _add_inline_tokens(cell, tokens, shared_strings)


def _referenced_package_parts(entries: dict[str, bytes]) -> set[str]:
    referenced = set()
    for name, raw in entries.items():
        if not name.endswith(".rels"):
            continue
        source_part = _source_part_from_rels(name)
        if source_part is None:
            continue
        try:
            root = _parse_xml(raw)
        except ET.ParseError:
            continue
        for node in root:
            if _local(node.tag) != "Relationship" or node.get("TargetMode", "").casefold() == "external":
                continue
            target = _resolve_target(source_part, node.get("Target", ""))
            if target:
                referenced.add(target)
    return referenced


def _remove_content_type_overrides(raw: bytes, removed_parts: set[str]) -> bytes | None:
    if not raw or not removed_parts:
        return None
    root = _parse_xml(raw)
    changed = False
    for node in list(root):
        if _local(node.tag) == "Override" and node.get("PartName", "").lstrip("/") in removed_parts:
            root.remove(node)
            changed = True
    return _serialize_xml(root, raw) if changed else None


def _write_linked_workbook(
    source: Path | bytes,
    destination_path: Path,
    manifest,
    attachments,
    records: list[dict[str, Any]],
) -> tuple[int, int]:
    """Remove OLE presentation nodes and add relative links, changing only needed parts."""
    source_input = io.BytesIO(source) if isinstance(source, (bytes, bytearray, memoryview)) else source
    with zipfile.ZipFile(source_input, "r") as source_zip:
        entries = {
            info.filename: source_zip.read(info)
            for info in source_zip.infolist()
            if not info.is_dir()
        }
        infos = {info.filename: info for info in source_zip.infolist() if not info.is_dir()}

    sheets_by_index = {sheet.index: sheet for sheet in manifest.sheets}
    objects_by_sheet: dict[int, list[tuple[Any, Any, dict[str, Any]]]] = defaultdict(list)
    for (obj, parsed), record in zip(attachments, records):
        objects_by_sheet[obj.sheet_index].append((obj, parsed, record))

    changed_parts: dict[str, bytes] = {}
    candidate_remove_parts = set()
    rewritten_sheets = 0

    for sheet_index, objects in objects_by_sheet.items():
        sheet = sheets_by_index.get(sheet_index)
        if sheet is None:
            continue
        sheet_part = sheet.part_name
        sheet_raw = entries.get(sheet_part)
        if sheet_raw is None:
            continue
        sheet_root = _parse_xml(sheet_raw)
        remove_ids, icon_ids = _remove_ole_nodes(sheet_root)
        shape_ids = {
            key for obj, _, _ in objects
            if (key := _shape_key(obj.shape_id)) is not None
        }

        relationships_part = _rels_part(sheet_part)
        relationship_root = _ensure_relationship_root(entries.get(relationships_part))
        relationship_rows = _relationship_rows(relationship_root)
        sheet_relationships = {
            rel_id: (
                _local(node.get("Type", "").rstrip("/").rsplit("/", 1)[-1]),
                node.get("Target", ""),
                node.get("TargetMode", "").casefold() == "external",
            )
            for rel_id, node in relationship_rows.items()
        }

        for rel_id in remove_ids:
            node = relationship_rows.get(rel_id)
            if node is None:
                continue
            target = node.get("Target", "")
            if node.get("TargetMode", "").casefold() != "external":
                resolved = _resolve_target(sheet_part, target)
                if resolved:
                    candidate_remove_parts.add(resolved)
            relationship_root.remove(node)

        drawing_xml_updates = {}
        for rel_id, (rel_type, target, external) in sheet_relationships.items():
            if external or rel_type not in {"drawing", "vmlDrawing"}:
                continue
            target_part = _resolve_target(sheet_part, target)
            if not target_part or target_part not in entries:
                continue
            update = _remove_shapes_from_part(
                entries[target_part], shape_ids,
                "drawing" if rel_type == "drawing" else "vmlDrawing",
            )
            if update is not None:
                drawing_xml_updates[target_part] = update
                if rel_type == "drawing":
                    # Drawing XML commonly has a separate relationship file.
                    drawing_rels = _rels_part(target_part)
                    if drawing_rels in entries:
                        try:
                            dr_root = _parse_xml(entries[drawing_rels])
                            for rel in dr_root:
                                if _local(rel.tag) == "Relationship" and rel.get("TargetMode", "").casefold() != "external":
                                    part = _resolve_target(target_part, rel.get("Target", ""))
                                    if part:
                                        candidate_remove_parts.add(part)
                        except ET.ParseError:
                            pass

        for part, data in drawing_xml_updates.items():
            changed_parts[part] = data

        # Remove icon relationship records only when the edited worksheet no
        # longer contains a reference to them.
        used_ids = {
            value for node in sheet_root.iter()
            for key, value in node.attrib.items()
            if _local(key) in {"id", "relid"}
        }
        for rel_id in icon_ids:
            node = relationship_rows.get(rel_id)
            if node is not None and rel_id not in used_ids:
                target = node.get("Target", "")
                resolved = _resolve_target(sheet_part, target) if node.get("TargetMode", "").casefold() != "external" else None
                if resolved:
                    candidate_remove_parts.add(resolved)
                relationship_root.remove(node)

        cell_links: dict[str, dict[str, Any]] = {}
        for obj, _, record in objects:
            if obj.row is None or obj.column is None:
                continue
            reference = _cell_ref(obj.row, obj.column)
            item = cell_links.setdefault(reference, {
                "row": obj.row,
                "column": obj.column,
                "tokens": [],
                "target": None,
            })
            item["tokens"].append(record["link_id"])
            if len(item["tokens"]) > 1:
                sheet_part = sheets_by_index[obj.sheet_index].part_name
                relative_target = posixpath.relpath(
                    record["subfolder"],
                    start=posixpath.dirname(sheet_part) or ".",
                )
                item["target"] = quote(relative_target, safe="/.")
            if item["target"] is None:
                if record.get("rel_path"):
                    sheet_part = sheets_by_index[sheet_index].part_name
                    relative_target = posixpath.relpath(
                        record["rel_path"],
                        start=posixpath.dirname(sheet_part) or ".",
                    )
                    item["target"] = quote(relative_target, safe="/.")
                elif obj.is_external and obj.external_target:
                    item["target"] = obj.external_target

        shared_strings = _shared_string_values(entries)
        sheet_data = next(
            (node for node in sheet_root if _local(node.tag) == "sheetData"),
            None,
        )
        if sheet_data is not None and cell_links:
            _insert_hyperlinks(
                sheet_root, sheet_data, cell_links, shared_strings, relationship_root
            )

        changed_parts[sheet_part] = _serialize_xml(sheet_root, sheet_raw)
        changed_parts[relationships_part] = _serialize_xml(
            relationship_root, entries.get(relationships_part)
        )
        rewritten_sheets += 1

    entries.update(changed_parts)
    still_referenced = _referenced_package_parts(entries)
    removable = {
        part for part in candidate_remove_parts
        if part in entries and part not in still_referenced
    }
    for part in removable:
        entries.pop(part, None)

    content_types_update = _remove_content_type_overrides(
        entries.get("[Content_Types].xml"), removable
    )
    if content_types_update is not None:
        entries["[Content_Types].xml"] = content_types_update

    destination_path.parent.mkdir(parents=True, exist_ok=True)
    fd, temp_name = tempfile.mkstemp(
        prefix=destination_path.name + ".",
        suffix=".tmp",
        dir=destination_path.parent,
    )
    os.close(fd)
    try:
        with zipfile.ZipFile(temp_name, "w", allowZip64=True) as target_zip:
            for name, data in entries.items():
                original_info = infos.get(name)
                if original_info is not None:
                    info = zipfile.ZipInfo(name, date_time=original_info.date_time)
                    info.compress_type = original_info.compress_type
                    info.comment = original_info.comment
                    info.extra = original_info.extra
                    info.internal_attr = original_info.internal_attr
                    info.external_attr = original_info.external_attr
                    info.create_system = original_info.create_system
                else:
                    info = zipfile.ZipInfo(name)
                    info.compress_type = zipfile.ZIP_DEFLATED
                target_zip.writestr(info, data)
        os.replace(temp_name, destination_path)
    except Exception:
        try:
            os.unlink(temp_name)
        except OSError:
            pass
        raise

    return rewritten_sheets, len(removable)


def _safe_extension(extension: str | None) -> str:
    if not extension:
        return ".bin"
    candidate = extension.lower()
    if not re.fullmatch(r"\.[a-z0-9]{1,12}", candidate):
        return ".bin"
    return candidate


def _validate_relative_path(value: str) -> Path:
    pure = PurePosixPath(value)
    if pure.is_absolute() or any(part in ("", ".", "..") for part in pure.parts):
        raise ValueError(f"unsafe attachment path in conversion map: {value!r}")
    if "\\" in value or "\x00" in value or any(":" in part for part in pure.parts):
        raise ValueError(f"unsafe attachment path in conversion map: {value!r}")
    if any(part.endswith((".", " ")) for part in pure.parts):
        raise ValueError(f"unsafe attachment path in conversion map: {value!r}")
    return Path(*pure.parts)


def _resolve_output_path(output_dir: Path, relative_path: str) -> Path:
    """Resolve a generated relative path and prevent traversal through symlinks."""
    root = output_dir.resolve()
    candidate = (root / _validate_relative_path(relative_path)).resolve()
    if root not in candidate.parents:
        raise ValueError(f"attachment output escapes output directory: {relative_path!r}")
    return candidate


def _raw_attachment_payload(obj):
    """Expose only the original OPC target bytes; never inspect embedded formats."""
    if obj.is_external:
        return SimpleNamespace(
            data=None, display_name=None, format_id=None, extension=".url",
            extractor="external_relationship", status="external_reference",
            source_stream_path=None, emf_name=None, text_name=None,
            declared_extension=None, magic_extension=None,
        )
    raw = obj.raw_blob if isinstance(obj.raw_blob, (bytes, bytearray, memoryview)) else None
    part_name = str(obj.embedding_part or "")
    suffix = PurePosixPath(part_name).suffix.lower()
    if not (1 <= len(suffix) <= 16 and suffix[1:].isalnum()):
        suffix = ".bin"
    return SimpleNamespace(
        data=bytes(raw) if raw is not None else None,
        display_name=PurePosixPath(part_name).name or None,
        format_id=None, extension=suffix, extractor="raw_opc_part",
        status="raw_preserved" if raw is not None else "missing_embedding",
        source_stream_path=None, emf_name=None, text_name=None,
        declared_extension=suffix if raw is not None else None,
        magic_extension=None,
    )


def _build_records(output_dir: Path, manifest, attachments):
    records = []
    grouped = defaultdict(int)
    exported = 0
    external = 0
    unplaced = 0
    for aid, (obj, parsed) in enumerate(attachments, 1):
        selected = _raw_attachment_payload(obj)
        extension = _safe_extension(selected.extension)
        link_id = f"OLE_{aid:04d}"
        if obj.row is None or obj.column is None:
            unplaced += 1
            subfolder = f"attachments/unplaced"
        else:
            subfolder = f"attachments/s{obj.sheet_index:02d}/r{obj.row:04d}/c{obj.column:02d}"
        grouped[(obj.sheet_index, obj.row, obj.column)] += 1
        rel_path = f"{subfolder}/{aid:04d}{extension}" if selected.data is not None else ""
        if selected.data is not None:
            disk_path = _resolve_output_path(output_dir, rel_path)
            disk_path.parent.mkdir(parents=True, exist_ok=True)
            # Re-resolve after mkdir in case a pre-existing symlink was in
            # the path hierarchy.
            disk_path = _resolve_output_path(output_dir, rel_path)
            disk_path.write_bytes(selected.data)
            exported += 1
        if obj.is_external:
            external += 1
        raw_blob = obj.raw_blob or b""
        data = selected.data or b""
        record = {
            "id": aid,
            "link_id": link_id,
            "unique_prefix": f"s{obj.sheet_index:02d}_r{(obj.row or 0):04d}_c{(obj.column or 0):02d}_{aid:04d}",
            "subfolder": subfolder,
            "rel_path": rel_path,
            "sheet_idx": obj.sheet_index,
            "sheet_name": obj.sheet_name,
            "r": obj.row or "",
            "c": obj.column or "",
            "row_off": obj.row_offset,
            "col_off": obj.column_offset,
            "ord": obj.ordinal,
            "file_name_text": selected.text_name or "",
            "file_name_emf": selected.emf_name or "",
            "display_name": selected.display_name or f"{aid:04d}{extension}",
            "ext": extension,
            "declared_ext": selected.declared_extension or "",
            "magic_ext": selected.magic_extension or "",
            "format_id": selected.format_id or "",
            "extractor": selected.extractor,
            "payload_status": selected.status,
            "parser_status": getattr(parsed, "status", "not_parsed") if parsed is not None else "not_parsed",
            "prog_id": obj.program_id or "",
            "relationship_type": obj.relationship_type or "",
            "source_entry": obj.embedding_part or "",
            "icon_entry": obj.icon_part or "",
            "external_target": obj.external_target or "",
            "is_external": bool(obj.is_external),
            "data_size": len(data) if selected.data is not None else 0,
            "data_sha256": hashlib.sha256(data).hexdigest() if selected.data is not None else "",
            "raw_size": len(raw_blob),
            "raw_sha256": hashlib.sha256(raw_blob).hexdigest() if raw_blob else "",
            "read_error": obj.read_error or "",
            "_data": selected.data,
            "_raw": raw_blob,
            "_source_stream_path": "/".join(selected.source_stream_path or ()),
        }
        records.append(record)
    return records, exported, external, unplaced


def _write_csv(path: Path, records: list[dict[str, Any]]) -> None:
    """Write the CSV atomically so interrupted runs do not leave a partial map."""
    path.parent.mkdir(parents=True, exist_ok=True)
    fd, temporary_name = tempfile.mkstemp(
        prefix=path.name + ".", suffix=".tmp", dir=path.parent
    )
    try:
        with os.fdopen(fd, "w", newline="", encoding="utf-8-sig") as handle:
            writer = csv.DictWriter(handle, fieldnames=_CSV_FIELDS, extrasaction="ignore")
            writer.writeheader()
            writer.writerows(records)
            handle.flush()
            os.fsync(handle.fileno())
        os.replace(temporary_name, path)
    except Exception:
        try:
            os.unlink(temporary_name)
        except OSError:
            pass
        raise


def _append_application_tables(db_path: Path, records: list[dict[str, Any]], manifest, fixed_path: Path, csv_path: Path):
    import duckdb

    connection = duckdb.connect(str(db_path))
    try:
        connection.execute("BEGIN")
        connection.execute(
            """CREATE TABLE _internal.ole_map(
                id BIGINT PRIMARY KEY, link_id VARCHAR UNIQUE, unique_prefix VARCHAR,
                subfolder VARCHAR, rel_path VARCHAR, sheet_idx INTEGER, sheet_name VARCHAR,
                row_num INTEGER, column_num INTEGER, row_offset BIGINT, column_offset BIGINT,
                ordinal INTEGER, file_name_text VARCHAR, file_name_emf VARCHAR,
                display_name VARCHAR, extension VARCHAR, declared_ext VARCHAR, magic_ext VARCHAR,
                format_id VARCHAR, extractor VARCHAR, payload_status VARCHAR, parser_status VARCHAR,
                program_id VARCHAR, relationship_type VARCHAR, source_entry VARCHAR, icon_entry VARCHAR,
                external_target VARCHAR, is_external BOOLEAN, data_size UBIGINT,
                data_sha256 VARCHAR, raw_size UBIGINT, raw_sha256 VARCHAR, read_error VARCHAR,
                source_stream_path VARCHAR, data_blob BLOB, raw_blob BLOB
            )"""
        )
        connection.execute(
            """CREATE TABLE _internal.cell_links(
                sheet_idx INTEGER, sheet_name VARCHAR, row_num INTEGER, column_num INTEGER,
                ordinal INTEGER, link_id VARCHAR
            )"""
        )
        rows = []
        links = []
        for record in records:
            rows.append([
                record["id"], record["link_id"], record["unique_prefix"], record["subfolder"],
                record["rel_path"], record["sheet_idx"], record["sheet_name"],
                record["r"] or None, record["c"] or None, record["row_off"], record["col_off"],
                record["ord"], record["file_name_text"] or None, record["file_name_emf"] or None,
                record["display_name"], record["ext"], record["declared_ext"] or None,
                record["magic_ext"] or None, record["format_id"] or None, record["extractor"],
                record["payload_status"], record["parser_status"], record["prog_id"] or None,
                record["relationship_type"] or None, record["source_entry"] or None,
                record["icon_entry"] or None, record["external_target"] or None,
                record["is_external"], record["data_size"], record["data_sha256"] or None,
                record["raw_size"], record["raw_sha256"] or None, record["read_error"] or None,
                record["_source_stream_path"] or None, record["_data"], record["_raw"],
            ])
            if record["r"] and record["c"]:
                links.append([
                    record["sheet_idx"], record["sheet_name"], record["r"], record["c"],
                    record["ord"], record["link_id"],
                ])
        if rows:
            connection.executemany(
                "INSERT INTO _internal.ole_map VALUES (" + ",".join(["?"] * 36) + ")",
                rows,
            )
        if links:
            connection.executemany(
                "INSERT INTO _internal.cell_links VALUES (?,?,?,?,?,?)",
                links,
            )
        connection.execute(
            """CREATE OR REPLACE VIEW _internal.v_cell_attachments AS
            SELECT l.sheet_idx, l.sheet_name, l.row_num, l.column_num, l.ordinal,
                   l.link_id, m.display_name, m.rel_path, m.extension, m.data_size,
                   m.data_sha256, m.data_blob, m.raw_blob, m.payload_status
            FROM _internal.cell_links l
            JOIN _internal.ole_map m USING (link_id)"""
        )
        connection.execute(
            """CREATE TABLE _internal.application_outputs(
                output_name VARCHAR PRIMARY KEY, output_path VARCHAR, sha256 VARCHAR
            )"""
        )
        output_rows = []
        for path in (fixed_path, csv_path):
            if path.is_file():
                digest = hashlib.sha256(path.read_bytes()).hexdigest()
                output_rows.append([path.name, str(path), digest])
        if output_rows:
            connection.executemany(
                "INSERT INTO _internal.application_outputs VALUES (?,?,?)",
                output_rows,
            )
        connection.execute("COMMIT")
    except Exception:
        try:
            connection.execute("ROLLBACK")
        except Exception:
            pass
        raise
    finally:
        connection.close()


def _verify_attachment_files(output_dir: Path, records: list[dict[str, Any]]) -> list[str]:
    """Verify every exported attachment file against its CSV size and SHA-256."""
    errors = []
    for record in records:
        if record["is_external"]:
            if record["rel_path"] or record["_data"] is not None:
                errors.append(f"{record['link_id']}: external link must not create a local payload file")
            continue
        if not record["rel_path"]:
            errors.append(f"{record['link_id']}: no exported payload path")
            continue
        try:
            path = _resolve_output_path(output_dir, record["rel_path"])
            raw = path.read_bytes()
        except (OSError, ValueError) as exc:
            errors.append(f"{record['link_id']}: cannot read exported attachment: {exc}")
            continue
        digest = hashlib.sha256(raw).hexdigest()
        if len(raw) != record["data_size"] or digest != record["data_sha256"]:
            errors.append(
                f"{record['link_id']}: exported size/hash mismatch "
                f"(size {len(raw)}/{record['data_size']}, sha256 {digest}/{record['data_sha256']})"
            )
    return errors


def _verify_csv_map(csv_path: Path, records: list[dict[str, Any]]) -> list[str]:
    errors = []
    try:
        with csv_path.open("r", encoding="utf-8-sig", newline="") as handle:
            rows = list(csv.DictReader(handle))
    except (OSError, csv.Error) as exc:
        return [f"ole_map.csv: cannot read CSV: {exc}"]
    if len(rows) != len(records):
        errors.append(f"ole_map.csv: row count {len(rows)} != expected {len(records)}")
        return errors
    for expected, actual in zip(records, rows):
        for field in ("id", "link_id", "rel_path", "sheet_idx", "sheet_name", "r", "c",
                      "data_size", "data_sha256", "raw_size", "raw_sha256"):
            expected_value = "" if expected.get(field) is None else str(expected.get(field, ""))
            if actual.get(field, "") != expected_value:
                errors.append(
                    f"ole_map.csv: {expected.get('link_id')} field {field} "
                    f"{actual.get(field)!r} != {expected_value!r}"
                )
    return errors


def _verify_fixed_workbook(
    fixed_path: Path,
    manifest,
    records: list[dict[str, Any]],
) -> list[str]:
    """Verify OLE nodes were removed and each placed OLE ID has a cell hyperlink."""
    errors = []
    sheets_by_index = {sheet.index: sheet for sheet in manifest.sheets}
    grouped: dict[tuple[int, int, int], list[dict[str, Any]]] = defaultdict(list)
    for record in records:
        if record["r"] and record["c"]:
            grouped[(record["sheet_idx"], int(record["r"]), int(record["c"]))].append(record)

    try:
        with zipfile.ZipFile(fixed_path, "r") as package:
            for sheet_index, sheet in sheets_by_index.items():
                try:
                    root = ET.fromstring(package.read(sheet.part_name))
                except (KeyError, ET.ParseError, OSError, RuntimeError) as exc:
                    errors.append(f"{sheet.name}: cannot inspect fixed worksheet XML: {exc}")
                    continue
                remaining = sum(1 for node in root.iter() if _local(node.tag) == "oleObject")
                if remaining:
                    errors.append(f"{sheet.name}: {remaining} OLE presentation node(s) remain")

                rels_name = _rels_part(sheet.part_name)
                relationships = {}
                if rels_name in package.namelist():
                    try:
                        rel_root = ET.fromstring(package.read(rels_name))
                        relationships = _relationship_rows(rel_root)
                    except (KeyError, ET.ParseError, OSError, RuntimeError) as exc:
                        errors.append(f"{sheet.name}: cannot inspect relationships: {exc}")
                hyperlinks_node = next(
                    (node for node in root if _local(node.tag) == "hyperlinks"),
                    None,
                )
                hyperlinks = {}
                if hyperlinks_node is not None:
                    for node in hyperlinks_node:
                        if _local(node.tag) == "hyperlink":
                            hyperlinks[node.get("ref", "")] = node

                for (idx, row_num, column_num), items in grouped.items():
                    if idx != sheet_index:
                        continue
                    reference = _cell_ref(row_num, column_num)
                    hyperlink = hyperlinks.get(reference)
                    if hyperlink is None:
                        errors.append(f"{sheet.name}!{reference}: missing hyperlink for {items[0]['link_id']}")
                        continue
                    tooltip = hyperlink.get("tooltip", "")
                    missing_ids = [item["link_id"] for item in items if item["link_id"] not in tooltip]
                    if missing_ids:
                        errors.append(
                            f"{sheet.name}!{reference}: hyperlink tooltip missing IDs {missing_ids!r}"
                        )
                    relation_id = _attr_by_local(hyperlink, "id")
                    relation = relationships.get(relation_id) if relation_id else None
                    if relation is None:
                        errors.append(f"{sheet.name}!{reference}: hyperlink relationship {relation_id!r} is missing")
                        continue
                    if relation.get("TargetMode", "").casefold() != "external":
                        errors.append(f"{sheet.name}!{reference}: attachment hyperlink is not external")
    except (OSError, zipfile.BadZipFile) as exc:
        errors.append(f"fixed workbook: cannot open ZIP package: {exc}")
    return errors


def _verify_duckdb(
    db_path: Path,
    records: list[dict[str, Any]],
    source_sha256: str,
) -> list[str]:
    """Check DB map cardinality, source BLOB hash and every stored payload hash."""
    import duckdb

    errors = []
    connection = duckdb.connect(str(db_path), read_only=True)
    try:
        source_row = connection.execute(
            "SELECT byte_size, sha256, raw_blob FROM _internal.source_workbook WHERE id=1"
        ).fetchone()
        if source_row is None:
            errors.append("DuckDB: source_workbook row is missing")
        else:
            source_blob = source_row[2]
            if len(source_blob) != source_row[0] or hashlib.sha256(source_blob).hexdigest() != source_row[1]:
                errors.append("DuckDB: source XLSX BLOB size/hash mismatch")
            if source_row[1] != source_sha256:
                errors.append("DuckDB: source XLSX hash differs from conversion input")
        map_rows = connection.execute(
            "SELECT link_id, data_size, data_sha256, data_blob, raw_size, raw_sha256, raw_blob "
            "FROM _internal.ole_map ORDER BY id"
        ).fetchall()
        if len(map_rows) != len(records):
            errors.append(f"DuckDB: ole_map row count {len(map_rows)} != expected {len(records)}")
        for expected, actual in zip(records, map_rows):
            link_id, data_size, data_sha, data_blob, raw_size, raw_sha, raw_blob = actual
            if link_id != expected["link_id"]:
                errors.append(f"DuckDB: unexpected map ID {link_id!r}")
                continue
            if expected["_data"] is not None:
                if data_blob is None or len(data_blob) != data_size or hashlib.sha256(data_blob).hexdigest() != data_sha:
                    errors.append(f"DuckDB: payload BLOB integrity mismatch for {link_id}")
                elif data_blob != expected["_data"]:
                    errors.append(f"DuckDB: payload BLOB differs from exported file for {link_id}")
            if expected["_raw"]:
                if raw_blob is None or len(raw_blob) != raw_size or hashlib.sha256(raw_blob).hexdigest() != raw_sha:
                    errors.append(f"DuckDB: raw embedding BLOB integrity mismatch for {link_id}")
                elif raw_blob != expected["_raw"]:
                    errors.append(f"DuckDB: raw embedding BLOB differs from XLSX object for {link_id}")
        actual_links = connection.execute(
            "SELECT sheet_idx, row_num, column_num, ordinal, link_id "
            "FROM _internal.cell_links ORDER BY sheet_idx, row_num, column_num, ordinal"
        ).fetchall()
        expected_links = sorted(
            (
                record["sheet_idx"], int(record["r"]), int(record["c"]),
                record["ord"], record["link_id"],
            )
            for record in records if record["r"] and record["c"]
        )
        if actual_links != expected_links:
            errors.append(
                f"DuckDB: cell_links mapping differs from source objects "
                f"({len(actual_links)} rows vs {len(expected_links)} expected)"
            )
    except Exception as exc:
        errors.append(f"DuckDB: verification query failed: {exc}")
    finally:
        connection.close()
    return errors


class _NamedBytesIO(io.BytesIO):
    """BytesIO carrying the original filename for the DuckDB source manifest."""

    def __init__(self, data: bytes, name: str):
        super().__init__(data)
        self.name = name


def run_conversion(
    source_xlsx: str | Path,
    output_directory: str | Path,
    *,
    header_row: int | None = 1,
    ansi_encoding: str | None = None,
    max_blob_size: int = 64 * 1024 * 1024,
    max_entries: int = 100_000,
    max_total_uncompressed: int = 512 * 1024 * 1024,
    max_xml_size: int = 16 * 1024 * 1024,
    max_structure_elements: int = 2_000_000,
    max_projection_cells: int = 5_000_000,
    max_stream_bytes: int | None = None,
    max_total_stream_bytes: int | None = None,
    max_directory_entries: int | None = 100_000,
    max_part_size: int | None = None,
    include_stream_blobs: bool = True,
    registry=None,
    signature_registry=None,
) -> ApplicationReport:
    """Run extraction, link-workbook creation, CSV generation and DuckDB export."""
    source_path = Path(source_xlsx).expanduser().resolve()
    if not source_path.is_file():
        raise FileNotFoundError(source_path)
    if source_path.suffix.casefold() != ".xlsx":
        raise ValueError("input must be an .xlsx file")
    if header_row is not None and (
        not isinstance(header_row, int) or isinstance(header_row, bool) or header_row < 1
    ):
        raise ValueError("header_row must be a positive 1-based row number or None")
    positive_limits = {
        "max_blob_size": max_blob_size,
        "max_entries": max_entries,
        "max_total_uncompressed": max_total_uncompressed,
        "max_xml_size": max_xml_size,
        "max_structure_elements": max_structure_elements,
        "max_projection_cells": max_projection_cells,
    }
    for limit_name, limit_value in positive_limits.items():
        if not isinstance(limit_value, int) or isinstance(limit_value, bool) or limit_value < 1:
            raise ValueError(f"{limit_name} must be a positive integer")
    optional_limits = {
        "max_part_size": max_part_size,
        "max_stream_bytes": max_stream_bytes,
        "max_total_stream_bytes": max_total_stream_bytes,
        "max_directory_entries": max_directory_entries,
    }
    for limit_name, limit_value in optional_limits.items():
        if limit_value is not None and (
            not isinstance(limit_value, int) or isinstance(limit_value, bool) or limit_value < 1
        ):
            raise ValueError(f"{limit_name} must be a positive integer or None")
    output_dir = Path(output_directory).expanduser().resolve()
    output_dir.mkdir(parents=True, exist_ok=True)
    if output_dir == source_path.parent and source_path.stem == output_dir.name:
        raise ValueError("output directory must not replace the source workbook directory")

    source_blob = source_path.read_bytes()
    source_input = io.BytesIO(source_blob)
    manifest = read_xlsx_manifest(
        source_input,
        max_blob_size=max_blob_size,
        max_entries=max_entries,
        max_total_uncompressed=max_total_uncompressed,
        max_xml_size=max_xml_size,
    )
    # XLSX conversion preserves the exact embedded OPC part bytes. OLE/CFB
    # inspection is an independent operation and is deliberately not invoked.
    attachments = [(obj, None) for obj in manifest.objects]

    attachments_dir = output_dir / "attachments"
    if attachments_dir.is_symlink():
        raise ValueError("attachments output directory must not be a symbolic link")
    if attachments_dir.exists() and not attachments_dir.is_dir():
        raise ValueError("attachments output path exists and is not a directory")
    attachments_dir.mkdir(parents=True, exist_ok=True)
    records, exported, external, unplaced = _build_records(
        output_dir, manifest, attachments
    )
    csv_path = output_dir / "ole_map.csv"
    _write_csv(csv_path, records)
    fixed_path = output_dir / f"{source_path.stem}_fixed.xlsx"
    rewritten_sheets, removed_parts = _write_linked_workbook(
        source_blob, fixed_path, manifest, attachments, records
    )
    verification_errors = []
    verification_errors.extend(_verify_attachment_files(output_dir, records))
    verification_errors.extend(_verify_csv_map(csv_path, records))
    verification_errors.extend(_verify_fixed_workbook(fixed_path, manifest, records))
    db_path = output_dir / f"{source_path.stem}.duckdb"
    temporary_db_path = output_dir / f".{source_path.stem}.building.duckdb"
    import duckdb
    if temporary_db_path.exists():
        temporary_db_path.unlink()

    try:
        db_report = convert_xlsx_to_duckdb(
            _NamedBytesIO(source_blob, source_path.name),
            temporary_db_path,
            header_row=header_row,
            registry=registry,
            signature_registry=signature_registry,
            ansi_encoding=ansi_encoding,
            include_stream_blobs=include_stream_blobs,
            max_blob_size=max_blob_size,
            max_part_size=max_part_size,
            max_entries=max_entries,
            max_total_uncompressed=max_total_uncompressed,
            max_xml_size=max_xml_size,
            max_structure_elements=max_structure_elements,
            max_projection_cells=max_projection_cells,
            max_stream_bytes=max_stream_bytes,
            max_total_stream_bytes=max_total_stream_bytes,
            max_directory_entries=max_directory_entries,
            manifest=manifest,
            attachments=attachments,
        )
        _append_application_tables(temporary_db_path, records, manifest, fixed_path, csv_path)
        source_sha256 = hashlib.sha256(source_blob).hexdigest()
        verification_errors.extend(
            _verify_duckdb(temporary_db_path, records, source_sha256)
        )
        if verification_errors:
            diagnostic_connection = duckdb.connect(str(temporary_db_path))
            try:
                diagnostic_connection.execute(
                    "UPDATE _internal.conversion_diagnostics SET value='false' WHERE metric='conversion_complete'"
                )
                diagnostic_connection.execute(
                    "UPDATE _internal.conversion_diagnostics SET value=? WHERE metric='incomplete_reasons'",
                    [json.dumps(["application_integrity_checks_failed"], ensure_ascii=False)],
                )
                diagnostic_connection.execute(
                    "INSERT OR REPLACE INTO _internal.conversion_diagnostics VALUES ('application_verification_error_count', ?)",
                    [str(len(verification_errors))],
                )
                diagnostic_connection.execute(
                    "INSERT OR REPLACE INTO _internal.conversion_diagnostics VALUES ('application_verification_errors', ?)",
                    [json.dumps(verification_errors, ensure_ascii=False)],
                )
            finally:
                diagnostic_connection.close()
        os.replace(temporary_db_path, db_path)
    except Exception:
        try:
            temporary_db_path.unlink()
        except OSError:
            pass
        raise

    cell_link_count = sum(1 for record in records if record["r"] and record["c"])
    incomplete_reasons = list(db_report.incomplete_reasons)
    if any(record["read_error"] for record in records):
        incomplete_reasons.append("one_or_more_attachment_extraction_warnings")
    if any(not record["rel_path"] and not record["is_external"] for record in records):
        incomplete_reasons.append("one_or_more_attachments_have_no_exportable_payload")
    if verification_errors:
        incomplete_reasons.append("application_integrity_checks_failed")
    conversion_complete = db_report.conversion_complete and not incomplete_reasons
    # Reflect application-layer extraction results in the database diagnostics
    # as well as in the CLI report.
    import duckdb
    diagnostic_connection = duckdb.connect(str(db_path))
    try:
        diagnostic_connection.execute(
            "UPDATE _internal.conversion_diagnostics SET value=? WHERE metric='conversion_complete'",
            [str(conversion_complete).lower()],
        )
        diagnostic_connection.execute(
            "UPDATE _internal.conversion_diagnostics SET value=? WHERE metric='incomplete_reasons'",
            [json.dumps(list(dict.fromkeys(incomplete_reasons)), ensure_ascii=False)],
        )
        diagnostic_connection.execute(
            "INSERT OR REPLACE INTO _internal.conversion_diagnostics VALUES ('application_exported_payload_count', ?)",
            [str(exported)],
        )
        diagnostic_connection.execute(
            "INSERT OR REPLACE INTO _internal.conversion_diagnostics VALUES ('application_external_reference_count', ?)",
            [str(external)],
        )
        diagnostic_connection.execute(
            "INSERT OR REPLACE INTO _internal.conversion_diagnostics VALUES ('application_verification_error_count', ?)",
            [str(len(verification_errors))],
        )
        diagnostic_connection.execute(
            "INSERT OR REPLACE INTO _internal.conversion_diagnostics VALUES ('application_verification_errors', ?)",
            [json.dumps(verification_errors, ensure_ascii=False)],
        )
    finally:
        diagnostic_connection.close()
    db_report_dict = asdict(db_report)
    db_report_dict["conversion_complete"] = conversion_complete
    db_report_dict["incomplete_reasons"] = tuple(dict.fromkeys(incomplete_reasons))
    source_sha = hashlib.sha256(source_blob).hexdigest()
    return ApplicationReport(
        source_xlsx=str(source_path),
        output_directory=str(output_dir),
        fixed_xlsx=str(fixed_path),
        ole_map_csv=str(csv_path),
        attachments_directory=str(attachments_dir),
        duckdb_file=str(db_path),
        attachment_count=len(records),
        exported_payload_count=exported,
        external_reference_count=external,
        unplaced_object_count=unplaced,
        cell_link_count=cell_link_count,
        rewritten_worksheet_count=rewritten_sheets,
        removed_package_part_count=removed_parts,
        source_sha256=source_sha,
        conversion_complete=conversion_complete,
        incomplete_reasons=tuple(dict.fromkeys(incomplete_reasons)),
        verification_error_count=len(verification_errors),
        verification_errors=tuple(verification_errors),
        duckdb_report=db_report_dict,
    )
