"""OPC/XLSX relationship reader for embedded OLE/package objects.

This module intentionally depends only on the Python standard library. It
reads package relationships directly instead of relying on workbook libraries
that may not expose embedded objects or their original BLOBs.
"""
from __future__ import annotations

import posixpath
import zipfile
import xml.etree.ElementTree as ET
from dataclasses import dataclass
from urllib.parse import unquote

from .model import XlsxOleObject, XlsxSheet


class XlsxPackageError(ValueError):
    """Malformed or unsafe XLSX/OPC package."""


@dataclass(frozen=True)
class XlsxManifest:
    sheets: tuple[XlsxSheet, ...]
    objects: tuple[XlsxOleObject, ...]
    external_object_count: int = 0


def local(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def child(node, name: str):
    if node is None:
        return None
    return next((item for item in node if local(item.tag) == name), None)


def _resolve_target(source_part: str, target: str, external: bool) -> str:
    if external:
        return target
    decoded = unquote(target)
    # OPC relationship targets beginning with '/' are package-root relative.
    if decoded.startswith("/"):
        resolved = posixpath.normpath(decoded.lstrip("/"))
    else:
        resolved = posixpath.normpath(posixpath.join(posixpath.dirname(source_part), decoded))
    if resolved in ("", ".") or resolved == ".." or resolved.startswith("../") or resolved.startswith("/"):
        raise XlsxPackageError(f"relationship escapes package root: {target!r}")
    if "\\" in resolved:
        raise XlsxPackageError(f"invalid backslash in OPC part target: {target!r}")
    return resolved


def rels(package: zipfile.ZipFile, part: str) -> dict[str, tuple[str, str, bool]]:
    directory, base = posixpath.split(part)
    rel_part = posixpath.join(directory, "_rels", base + ".rels") if part else "_rels/.rels"
    try:
        root = ET.fromstring(package.read(rel_part))
    except KeyError:
        return {}
    except ET.ParseError as exc:
        raise XlsxPackageError(f"invalid relationships XML: {rel_part}") from exc

    result = {}
    for node in root:
        if local(node.tag) != "Relationship":
            continue
        rel_id = node.get("Id")
        target = node.get("Target")
        relationship_type = (node.get("Type") or "").rsplit("/", 1)[-1]
        if not rel_id or target is None:
            continue
        external = node.get("TargetMode", "").casefold() == "external"
        resolved = _resolve_target(part, target, external)
        result[rel_id] = (relationship_type, resolved, external)
    return result


def _relationship_id(node) -> str | None:
    return next((value for key, value in node.attrib.items() if local(key) == "id"), None)


def _anchor_cell(node, object_properties):
    """Read x14 objectPr anchor when present; keep unanchored objects."""
    anchor = child(object_properties, "anchor")
    if anchor is None:
        anchor = child(node, "anchor")
    frm = child(anchor, "from")
    if frm is None:
        return None, None, 0, 0
    row_node = child(frm, "row")
    col_node = child(frm, "col")
    row = column = None
    try:
        row = int(row_node.text) + 1 if row_node is not None and row_node.text else None
    except (TypeError, ValueError):
        pass
    try:
        column = int(col_node.text) + 1 if col_node is not None and col_node.text else None
    except (TypeError, ValueError):
        pass
    row_offset = child(frm, "rowOff")
    col_offset = child(frm, "colOff")
    try:
        roff = int(row_offset.text) if row_offset is not None and row_offset.text else 0
    except (TypeError, ValueError):
        roff = 0
    try:
        coff = int(col_offset.text) if col_offset is not None and col_offset.text else 0
    except (TypeError, ValueError):
        coff = 0
    return row, column, roff, coff


def _normalise_shape_id(value: str | None) -> str | None:
    """Normalize Excel ids such as '_x0000_s1025' and '1025'."""
    if not value:
        return None
    digits = "".join(character for character in value if character.isdigit())
    return str(int(digits)) if digits else value.casefold()


def _drawing_anchors(package, sheet_part: str, relationships: dict, names: set[str]):
    """Map DrawingML/VML graphic shape identifiers to one-based worksheet cells."""
    anchors = {}
    for relationship_type, drawing_part, external in relationships.values():
        if external or drawing_part not in names:
            continue
        if relationship_type not in {"drawing", "vmlDrawing"}:
            continue
        try:
            drawing_root = ET.fromstring(package.read(drawing_part))
        except (ET.ParseError, KeyError):
            continue

        if relationship_type == "drawing":
            for anchor_node in drawing_root.iter():
                if local(anchor_node.tag) not in {"oneCellAnchor", "twoCellAnchor", "absoluteAnchor"}:
                    continue
                start = child(anchor_node, "from")
                if start is None:
                    continue
                row_node = child(start, "row")
                col_node = child(start, "col")
                try:
                    row = int(row_node.text) + 1 if row_node is not None and row_node.text else None
                    column = int(col_node.text) + 1 if col_node is not None and col_node.text else None
                except (TypeError, ValueError):
                    continue
                row_off_node = child(start, "rowOff")
                col_off_node = child(start, "colOff")
                try:
                    row_offset = int(row_off_node.text) if row_off_node is not None and row_off_node.text else 0
                    column_offset = int(col_off_node.text) if col_off_node is not None and col_off_node.text else 0
                except (TypeError, ValueError):
                    row_offset = column_offset = 0
                for shape in anchor_node.iter():
                    if local(shape.tag) != "graphicFrame":
                        continue
                    non_visual = next((item for item in shape.iter() if local(item.tag) == "cNvPr"), None)
                    shape_id = _normalise_shape_id(non_visual.get("id") if non_visual is not None else None)
                    if shape_id:
                        anchors[shape_id] = (row, column, row_offset, column_offset)
        else:
            # Legacy VML controls expose the OLE shape id and row/column in ClientData.
            for shape in drawing_root.iter():
                if local(shape.tag) != "shape":
                    continue
                shape_id = _normalise_shape_id(shape.get("id"))
                client_data = next((item for item in shape.iter() if local(item.tag) == "ClientData"), None)
                if not shape_id or client_data is None:
                    continue
                row_node = child(client_data, "Row")
                col_node = child(client_data, "Column")
                row = column = None
                try:
                    row = int(row_node.text) + 1 if row_node is not None and row_node.text else None
                    column = int(col_node.text) + 1 if col_node is not None and col_node.text else None
                except (TypeError, ValueError):
                    pass
                row_offset = column_offset = 0
                anchor_node = child(client_data, "Anchor")
                if anchor_node is not None and anchor_node.text:
                    values = [part.strip() for part in anchor_node.text.split(",")]
                    if len(values) >= 4:
                        try:
                            column = column if column is not None else int(values[0]) + 1
                            row = row if row is not None else int(values[2]) + 1
                            column_offset = int(values[1])
                            row_offset = int(values[3])
                        except ValueError:
                            pass
                anchors[shape_id] = (row, column, row_offset, column_offset)
    return anchors


def read_xlsx_manifest(source) -> XlsxManifest:
    """Enumerate OLE/package relationships, icons and anchor-to-cell positions."""
    try:
        package_context = zipfile.ZipFile(source)
    except (OSError, zipfile.BadZipFile) as exc:
        raise XlsxPackageError("source is not a valid XLSX/OPC ZIP package") from exc

    with package_context as package:
        names = set(package.namelist())
        root_relationships = rels(package, "")
        office_document = next(
            (value for value in root_relationships.values()
             if value[0] == "officeDocument" and not value[2]),
            None,
        )
        if office_document is None:
            raise XlsxPackageError("missing internal officeDocument relationship")
        workbook_part = office_document[1]
        if workbook_part not in names:
            raise XlsxPackageError(f"workbook part missing: {workbook_part}")
        try:
            workbook = ET.fromstring(package.read(workbook_part))
        except ET.ParseError as exc:
            raise XlsxPackageError("invalid workbook XML") from exc
        workbook_relationships = rels(package, workbook_part)

        sheets = []
        sheet_nodes = child(workbook, "sheets")
        for index, node in enumerate(list(sheet_nodes) if sheet_nodes is not None else [], 1):
            rel_id = _relationship_id(node)
            relationship = workbook_relationships.get(rel_id)
            if local(node.tag) != "sheet" or not node.get("name") or not relationship:
                continue
            if relationship[2]:
                continue
            sheet_part = relationship[1]
            sheets.append(XlsxSheet(index, node.get("name"), sheet_part))

        objects = []
        ordinal = 0
        external_count = 0
        for sheet in sheets:
            if sheet.part_name not in names:
                continue
            try:
                sheet_xml = ET.fromstring(package.read(sheet.part_name))
            except ET.ParseError as exc:
                raise XlsxPackageError(f"invalid worksheet XML: {sheet.part_name}") from exc
            relationships = rels(package, sheet.part_name)
            drawing_anchors = _drawing_anchors(package, sheet.part_name, relationships, names)
            for node in sheet_xml.iter():
                if local(node.tag) != "oleObject":
                    continue
                ordinal += 1
                rel_id = _relationship_id(node)
                relationship = relationships.get(rel_id)
                relationship_type = None
                embedding_part = icon_part = external_target = None
                is_external = False
                if relationship:
                    relationship_type, target, is_external = relationship
                    if is_external:
                        external_count += 1
                        external_target = target
                    elif relationship_type in {"oleObject", "package"}:
                        embedding_part = target

                object_properties = next((item for item in node.iter() if local(item.tag) == "objectPr"), None)
                row, column, row_offset, column_offset = _anchor_cell(node, object_properties)
                shape_id = node.get("shapeId")
                if row is None or column is None:
                    fallback_anchor = drawing_anchors.get(_normalise_shape_id(shape_id))
                    if fallback_anchor:
                        row = row if row is not None else fallback_anchor[0]
                        column = column if column is not None else fallback_anchor[1]
                        row_offset = row_offset or fallback_anchor[2]
                        column_offset = column_offset or fallback_anchor[3]
                icon_rel_id = _relationship_id(object_properties) if object_properties is not None else None
                icon_relationship = relationships.get(icon_rel_id)
                if icon_relationship and icon_relationship[0] == "image" and not icon_relationship[2]:
                    icon_part = icon_relationship[1]

                raw_blob = package.read(embedding_part) if embedding_part in names else None
                icon_blob = package.read(icon_part) if icon_part in names else None
                read_error = None
                if embedding_part and raw_blob is None:
                    read_error = f"embedding part missing: {embedding_part}"
                if icon_part and icon_blob is None:
                    read_error = (read_error + "; " if read_error else "") + f"icon part missing: {icon_part}"

                objects.append(XlsxOleObject(
                    ordinal=ordinal,
                    sheet_name=sheet.name,
                    sheet_index=sheet.index,
                    row=row,
                    column=column,
                    relationship_type=relationship_type,
                    embedding_part=embedding_part,
                    icon_part=icon_part,
                    program_id=node.get("progId"),
                    raw_blob=raw_blob,
                    icon_blob=icon_blob,
                    read_error=read_error,
                    relationship_id=rel_id,
                    external_target=external_target,
                    is_external=is_external,
                    row_offset=row_offset,
                    column_offset=column_offset,
                    shape_id=shape_id,
                ))

        return XlsxManifest(tuple(sheets), tuple(objects), external_count)
