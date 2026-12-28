"""Standard XLSX/OPC relationship and embedded-part catalog reader.

This module intentionally depends only on the Python standard library. It
reads package relationships directly instead of relying on workbook libraries
that may not expose OPC embedded-part descriptors or their original BLOBs.
"""
from __future__ import annotations

import posixpath
import zipfile
import xml.etree.ElementTree as ET
from dataclasses import dataclass
from urllib.parse import unquote

from .model import XlsxControl, XlsxOleObject, XlsxSheet


class XlsxPackageError(ValueError):
    """Malformed or unsafe XLSX/OPC package."""


@dataclass(frozen=True)
class XlsxManifest:
    sheets: tuple[XlsxSheet, ...]
    objects: tuple[XlsxOleObject, ...]
    external_object_count: int = 0
    controls: tuple[XlsxControl, ...] = ()
    orphan_relationships: tuple[dict, ...] = ()



_DEFAULT_MAX_ENTRIES = 100_000
_DEFAULT_MAX_TOTAL_UNCOMPRESSED = 512 * 1024 * 1024
_DEFAULT_MAX_XML_PART = 16 * 1024 * 1024
_DEFAULT_MAX_BLOB_PART = 64 * 1024 * 1024


def _positive_limit(name: str, value: int) -> int:
    if not isinstance(value, int) or isinstance(value, bool) or value < 1:
        raise ValueError(f"{name} must be a positive integer")
    return value


def _read_part(package: zipfile.ZipFile, part: str, *, max_size: int, purpose: str) -> bytes:
    try:
        info = package.getinfo(part)
    except KeyError as exc:
        raise XlsxPackageError(f"{purpose} part missing: {part}") from exc
    if info.file_size > max_size:
        raise XlsxPackageError(
            f"{purpose} part exceeds configured size limit: {part} "
            f"({info.file_size} > {max_size} bytes)"
        )
    try:
        return package.read(info)
    except (zipfile.BadZipFile, OSError, RuntimeError) as exc:
        raise XlsxPackageError(f"cannot read {purpose} part: {part}") from exc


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


def rels(
    package: zipfile.ZipFile, part: str, *, max_xml_size: int = _DEFAULT_MAX_XML_PART
) -> dict[str, tuple[str, str, bool]]:
    directory, base = posixpath.split(part)
    rel_part = posixpath.join(directory, "_rels", base + ".rels") if part else "_rels/.rels"
    try:
        root = ET.fromstring(_read_part(
            package, rel_part, max_size=max_xml_size, purpose="relationships XML"
        ))
    except XlsxPackageError as exc:
        if "part missing:" in str(exc):
            return {}
        raise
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
        if rel_id in result:
            raise XlsxPackageError(f"duplicate relationship Id {rel_id!r} in {rel_part}")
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





def _iter_worksheet_descriptors(
    package: zipfile.ZipFile,
    part_name: str,
    target_names: set[str],
    *,
    max_size: int,
):
    """Yield complete object/control subtrees without retaining the worksheet tree.

    Only the current descriptor subtree is retained. Every other completed XML
    node is detached and cleared as soon as it closes.
    """
    try:
        info = package.getinfo(part_name)
    except KeyError as exc:
        raise XlsxPackageError(f"worksheet part missing: {part_name}") from exc
    if info.file_size > max_size:
        raise XlsxPackageError(
            f"worksheet XML exceeds max_worksheet_xml_size: {part_name} "
            f"({info.file_size} > {max_size} bytes)"
        )

    stack = []
    captured = None
    try:
        with package.open(info, "r") as member:
            for event, node in ET.iterparse(member, events=("start", "end")):
                if event == "start":
                    stack.append(node)
                    if captured is None and local(node.tag) in target_names:
                        captured = node
                    continue

                parent = stack[-2] if len(stack) > 1 else None
                if node is captured:
                    yield node
                    if parent is not None:
                        parent.remove(node)
                    node.clear()
                    captured = None
                elif captured is None:
                    if parent is not None:
                        parent.remove(node)
                    node.clear()
                stack.pop()
    except XlsxPackageError:
        raise
    except (ET.ParseError, KeyError, OSError, RuntimeError, zipfile.BadZipFile) as exc:
        raise XlsxPackageError(f"invalid worksheet XML: {part_name}") from exc

def _normalise_shape_id(value: str | None) -> str | None:
    """Normalize Excel ids such as '_x0000_s1025' and '1025'."""
    if not value:
        return None
    digits = "".join(character for character in value if character.isdigit())
    return str(int(digits)) if digits else value.casefold()


def _anchor_coordinates(anchor_node):
    """Return one-based start/end cells and their offsets for DrawingML/VML anchors."""
    start = child(anchor_node, "from")
    end = child(anchor_node, "to")

    def read_side(node):
        if node is None:
            return None, None, 0, 0
        row_node, col_node = child(node, "row"), child(node, "col")
        row_offset_node, col_offset_node = child(node, "rowOff"), child(node, "colOff")
        try:
            row = int(row_node.text) + 1 if row_node is not None and row_node.text else None
            column = int(col_node.text) + 1 if col_node is not None and col_node.text else None
            row_offset = int(row_offset_node.text) if row_offset_node is not None and row_offset_node.text else 0
            column_offset = int(col_offset_node.text) if col_offset_node is not None and col_offset_node.text else 0
        except (TypeError, ValueError):
            return None, None, 0, 0
        return row, column, row_offset, column_offset

    return (*read_side(start), *read_side(end))


def _drawing_anchors(
    package, sheet_part: str, relationships: dict, names: set[str], *,
    max_xml_size: int = _DEFAULT_MAX_XML_PART,
):
    """Map DrawingML/VML graphic shape identifiers to one-based worksheet cells."""
    anchors = {}
    for relationship_type, drawing_part, external in relationships.values():
        if external or drawing_part not in names:
            continue
        if relationship_type not in {"drawing", "vmlDrawing"}:
            continue
        try:
            drawing_root = ET.fromstring(_read_part(
                package, drawing_part, max_size=max_xml_size, purpose="drawing XML"
            ))
        except XlsxPackageError as exc:
            if "exceeds configured size limit" in str(exc):
                raise
            continue
        except ET.ParseError:
            continue

        if relationship_type == "drawing":
            for anchor_node in drawing_root.iter():
                if local(anchor_node.tag) not in {"oneCellAnchor", "twoCellAnchor", "absoluteAnchor"}:
                    continue
                coordinates = _anchor_coordinates(anchor_node)
                row, column, row_offset, column_offset, end_row, end_column, end_row_offset, end_column_offset = coordinates
                if row is None or column is None:
                    continue
                for shape in anchor_node.iter():
                    if local(shape.tag) != "graphicFrame":
                        continue
                    non_visual = next((item for item in shape.iter() if local(item.tag) == "cNvPr"), None)
                    shape_id = _normalise_shape_id(non_visual.get("id") if non_visual is not None else None)
                    if shape_id:
                        anchors[shape_id] = coordinates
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
                end_row = end_column = None
                end_row_offset = end_column_offset = 0
                anchor_node = child(client_data, "Anchor")
                if anchor_node is not None and anchor_node.text:
                    values = [part.strip() for part in anchor_node.text.split(",")]
                    try:
                        if len(values) >= 4:
                            column = column if column is not None else int(values[0]) + 1
                            row = row if row is not None else int(values[2]) + 1
                            column_offset = int(values[1])
                            row_offset = int(values[3])
                        if len(values) >= 8:
                            end_column = int(values[4]) + 1
                            end_column_offset = int(values[5])
                            end_row = int(values[6]) + 1
                            end_row_offset = int(values[7])
                    except ValueError:
                        end_row = end_column = None
                anchors[shape_id] = (
                    row, column, row_offset, column_offset,
                    end_row, end_column, end_row_offset, end_column_offset,
                )
    return anchors




_FORM_CONTROL_TYPES = {
    "button", "checkbox", "dialog", "drop", "edit", "group",
    "gbox", "label", "list", "radio", "scroll", "spin",
}


def _vml_form_controls(
    package: zipfile.ZipFile, relationships: dict, names: set[str],
    *, sheet_name: str, sheet_index: int, first_ordinal: int,
    existing_shape_ids: set[str], max_xml_size: int,
) -> list[XlsxControl]:
    """Inventory classic VML Form Controls, excluding comments and OLE pictures."""
    found = []
    ordinal = first_ordinal
    for rel_id, (rel_type, part_name, external) in relationships.items():
        if external or rel_type != "vmlDrawing" or part_name not in names:
            continue
        raw_vml = _read_part(
            package, part_name, max_size=max_xml_size, purpose="VML drawing XML"
        )
        try:
            root = ET.fromstring(raw_vml)
        except ET.ParseError as exc:
            raise XlsxPackageError(f"invalid VML drawing XML: {part_name}") from exc
        for shape in root.iter():
            if local(shape.tag) != "shape":
                continue
            client_data = next(
                (item for item in shape.iter() if local(item.tag) == "ClientData"), None
            )
            if client_data is None:
                continue
            object_type = (client_data.get("ObjectType") or "").casefold()
            if object_type not in _FORM_CONTROL_TYPES:
                continue
            shape_id = shape.get("id")
            normalized_id = _normalise_shape_id(shape_id)
            if normalized_id and normalized_id in existing_shape_ids:
                continue
            row_node, col_node = child(client_data, "Row"), child(client_data, "Column")
            try:
                row = int(row_node.text) + 1 if row_node is not None and row_node.text else None
                column = int(col_node.text) + 1 if col_node is not None and col_node.text else None
            except (TypeError, ValueError):
                row = column = None
            anchor_node = child(client_data, "Anchor")
            anchor_values = []
            if anchor_node is not None and anchor_node.text:
                anchor_values = [part.strip() for part in anchor_node.text.split(",")]
            fields: dict[str, Any] = {
                "vml_object_type": object_type,
                "vml_part": part_name,
                "vml_anchor": anchor_values,
            }
            for node in client_data:
                key = local(node.tag)
                if key in {"Row", "Column", "Anchor"}:
                    continue
                value = node.text.strip() if node.text else ""
                if value:
                    if key in fields:
                        current = fields[key]
                        fields[key] = current + [value] if isinstance(current, list) else [current, value]
                    else:
                        fields[key] = value
            ordinal += 1
            found.append(XlsxControl(
                ordinal=ordinal,
                sheet_name=sheet_name,
                sheet_index=sheet_index,
                name=shape.get("alt") or shape.get("title"),
                shape_id=shape_id,
                relationship_id=rel_id,
                control_part=part_name,
                control_type=object_type,
                raw_control=raw_vml,
                row=row,
                column=column,
                fields=fields,
            ))
            if normalized_id:
                existing_shape_ids.add(normalized_id)
    return found


def read_xlsx_manifest(
    source, *, max_entries: int = _DEFAULT_MAX_ENTRIES,
    max_total_uncompressed: int = _DEFAULT_MAX_TOTAL_UNCOMPRESSED,
    max_xml_size: int = _DEFAULT_MAX_XML_PART,
    max_worksheet_xml_size: int | None = None,
    max_blob_size: int = _DEFAULT_MAX_BLOB_PART,
    include_blobs: bool = True,
) -> XlsxManifest:
    """Catalog standard XLSX/OPC parts, relationships and embedded-object descriptors.

    The reader inspects only ZIP/OPC metadata and standard SpreadsheetML package
    structures. It does not parse the contents of embedded OLE, ActiveX, PDF,
    image or vendor-specific payloads. When include_blobs is enabled, eligible
    payloads are returned as opaque bytes without interpretation.

    The workbook, relationships, drawings and other metadata XML are limited
    by max_xml_size. Worksheet parts are scanned incrementally; only the current
    object/control descriptor subtree is retained. max_worksheet_xml_size is a
    separate optional cap (None uses max_total_uncompressed). Embedded/control
    payloads remain opaque and are bounded by max_blob_size.
    """
    max_entries = _positive_limit("max_entries", max_entries)
    max_total_uncompressed = _positive_limit("max_total_uncompressed", max_total_uncompressed)
    max_xml_size = _positive_limit("max_xml_size", max_xml_size)
    worksheet_xml_limit = (
        max_total_uncompressed
        if max_worksheet_xml_size is None
        else _positive_limit("max_worksheet_xml_size", max_worksheet_xml_size)
    )
    max_blob_size = _positive_limit("max_blob_size", max_blob_size)
    if not isinstance(include_blobs, bool):
        raise ValueError("include_blobs must be a boolean")
    try:
        package_context = zipfile.ZipFile(source)
    except (OSError, zipfile.BadZipFile) as exc:
        raise XlsxPackageError("source is not a valid XLSX/OPC ZIP package") from exc

    with package_context as package:
        infos = package.infolist()
        if len(infos) > max_entries:
            raise XlsxPackageError(
                f"ZIP member count exceeds configured limit ({len(infos)} > {max_entries})"
            )
        names = set()
        total_uncompressed = 0
        for info in infos:
            name = info.filename
            if not name or "\x00" in name or name.startswith("/") or "\\" in name:
                raise XlsxPackageError(f"invalid OPC ZIP member name: {name!r}")
            normalized = name.rstrip("/")
            parts = normalized.split("/")
            if any(part in ("", ".", "..") for part in parts) or posixpath.normpath(normalized) != normalized:
                raise XlsxPackageError(f"non-canonical OPC ZIP member name: {name!r}")
            if name in names:
                raise XlsxPackageError(f"duplicate OPC ZIP member name: {name!r}")
            names.add(name)
            total_uncompressed += info.file_size
            if total_uncompressed > max_total_uncompressed:
                raise XlsxPackageError(
                    "ZIP uncompressed size exceeds configured limit "
                    f"({total_uncompressed} > {max_total_uncompressed} bytes)"
                )
        root_relationships = rels(package, "", max_xml_size=max_xml_size)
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
            workbook = ET.fromstring(_read_part(
                package, workbook_part, max_size=max_xml_size, purpose="workbook XML"
            ))
        except XlsxPackageError:
            raise
        except ET.ParseError as exc:
            raise XlsxPackageError("invalid workbook XML") from exc
        workbook_relationships = rels(package, workbook_part, max_xml_size=max_xml_size)

        sheets = []
        sheet_nodes = child(workbook, "sheets")
        for index, node in enumerate(list(sheet_nodes) if sheet_nodes is not None else [], 1):
            rel_id = _relationship_id(node)
            relationship = workbook_relationships.get(rel_id)
            if local(node.tag) != "sheet" or not node.get("name") or not relationship:
                continue
            if relationship[2] or relationship[0] != "worksheet":
                # Chart sheets and other sheet-like parts are not worksheet
                # XML containers and cannot host this worksheet object model.
                continue
            sheet_part = relationship[1]
            if sheet_part not in names:
                raise XlsxPackageError(f"worksheet part missing: {sheet_part}")
            sheets.append(XlsxSheet(index, node.get("name"), sheet_part))

        objects = []
        controls = []
        orphan_relationships = []
        ordinal = 0
        control_ordinal = 0
        external_count = 0
        for sheet in sheets:
            if sheet.part_name not in names:
                raise XlsxPackageError(f"worksheet part missing: {sheet.part_name}")
            # Worksheet descriptors are scanned incrementally; a full
            # worksheet ElementTree is never materialized.
            relationships = rels(package, sheet.part_name, max_xml_size=max_xml_size)
            drawing_anchors = _drawing_anchors(
                package, sheet.part_name, relationships, names, max_xml_size=max_xml_size
            )
            used_relationship_ids = set()
            active_x_control_shape_ids = set()
            for node in _iter_worksheet_descriptors(
                package, sheet.part_name, {"oleObject", "control"},
                max_size=worksheet_xml_limit,
            ):
                descriptor_type = local(node.tag)
                if descriptor_type == "oleObject":
                    ordinal += 1
                    rel_id = _relationship_id(node)
                    if rel_id:
                        used_relationship_ids.add(rel_id)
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
                    icon_rel_id = _relationship_id(object_properties) if object_properties is not None else None
                    icon_relationship = relationships.get(icon_rel_id)
                    if icon_relationship and icon_relationship[0] == "image" and not icon_relationship[2]:
                        icon_part = icon_relationship[1]

                    anchor_node = child(object_properties, "anchor") if object_properties is not None else child(node, "anchor")
                    anchor_type = local(anchor_node.tag) if anchor_node is not None else None
                    if anchor_node is not None:
                        anchor_coordinates = _anchor_coordinates(anchor_node)
                        end_row = anchor_coordinates[4]
                        end_column = anchor_coordinates[5]
                        end_row_offset = anchor_coordinates[6]
                        end_column_offset = anchor_coordinates[7]
                    else:
                        end_row = end_column = None
                        end_row_offset = end_column_offset = 0
                    if anchor_node is None or row is None or column is None:
                        fallback_anchor = drawing_anchors.get(_normalise_shape_id(shape_id))
                        if fallback_anchor:
                            row = row if row is not None else fallback_anchor[0]
                            column = column if column is not None else fallback_anchor[1]
                            if anchor_node is None:
                                row_offset = fallback_anchor[2]
                                column_offset = fallback_anchor[3]
                                end_row = end_row if end_row is not None else fallback_anchor[4]
                                end_column = end_column if end_column is not None else fallback_anchor[5]
                                end_row_offset = end_row_offset or fallback_anchor[6]
                                end_column_offset = end_column_offset or fallback_anchor[7]
                            anchor_type = anchor_type or "drawingAnchor"
                    read_error = None
                    raw_blob = icon_blob = None
                    if include_blobs and embedding_part:
                        try:
                            raw_blob = _read_part(
                                package, embedding_part, max_size=max_blob_size, purpose="embedding"
                            )
                        except XlsxPackageError as exc:
                            read_error = str(exc)
                    if include_blobs and icon_part:
                        try:
                            icon_blob = _read_part(
                                package, icon_part, max_size=max_blob_size, purpose="icon"
                            )
                        except XlsxPackageError as exc:
                            read_error = (read_error + "; " if read_error else "") + str(exc)
                    if rel_id and relationship is None:
                        read_error = (read_error + "; " if read_error else "") + f"relationship missing: {rel_id}"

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
                        object_kind=(
                            "external_reference" if is_external else
                            "ole_object" if relationship_type == "oleObject" else
                            "embedded_package" if relationship_type == "package" else
                            "unknown"
                        ),
                        anchor_type=anchor_type,
                        end_row=end_row,
                        end_column=end_column,
                        end_row_offset=end_row_offset,
                        end_column_offset=end_column_offset,
                    ))


                elif descriptor_type == "control":
                    control_ordinal += 1
                    rel_id = _relationship_id(node)
                    if rel_id:
                        used_relationship_ids.add(rel_id)
                    relation = relationships.get(rel_id)
                    control_part = relation[1] if relation and not relation[2] else None
                    external_target = relation[1] if relation and relation[2] else None
                    related = rels(package, control_part, max_xml_size=max_xml_size) if control_part else {}
                    binary_part = next(
                        (target for rel_type, target, external in related.values()
                         if rel_type in {"activeXControlBinary", "activeXControl"} and not external),
                        None,
                    )
                    properties_part = next(
                        (target for rel_type, target, external in related.values()
                         if rel_type in {"ctrlProp", "controlProperties"} and not external),
                        None,
                    )
                    read_error = None
                    raw_control = raw_binary = raw_properties = None
                    control_xml_data = None
                    if control_part:
                        try:
                            control_xml_data = _read_part(
                                package, control_part, max_size=max_xml_size, purpose="control XML"
                            )
                            if include_blobs:
                                raw_control = control_xml_data
                        except XlsxPackageError as exc:
                            read_error = str(exc)
                    if include_blobs and binary_part:
                        try:
                            raw_binary = _read_part(
                                package, binary_part, max_size=max_blob_size, purpose="ActiveX binary"
                            )
                        except XlsxPackageError as exc:
                            read_error = (read_error + "; " if read_error else "") + str(exc)
                    if include_blobs and properties_part:
                        try:
                            raw_properties = _read_part(
                                package, properties_part, max_size=max_xml_size, purpose="control properties XML"
                            )
                        except XlsxPackageError as exc:
                            read_error = (read_error + "; " if read_error else "") + str(exc)
                    control_type = node.get("type")
                    if control_xml_data:
                        try:
                            control_xml = ET.fromstring(control_xml_data)
                            control_type = control_type or control_xml.get("classid") or local(control_xml.tag)
                        except ET.ParseError:
                            pass
                    shape_id = node.get("shapeId")
                    normalized_shape_id = _normalise_shape_id(shape_id)
                    if normalized_shape_id:
                        active_x_control_shape_ids.add(normalized_shape_id)
                    anchor = drawing_anchors.get(normalized_shape_id)
                    controls.append(XlsxControl(
                        ordinal=control_ordinal,
                        sheet_name=sheet.name,
                        sheet_index=sheet.index,
                        name=node.get("name"),
                        shape_id=shape_id,
                        relationship_id=rel_id,
                        control_part=control_part,
                        binary_part=binary_part,
                        properties_part=properties_part,
                        control_type=control_type,
                        raw_control=raw_control,
                        raw_binary=raw_binary,
                        raw_properties=raw_properties,
                        row=anchor[0] if anchor else None,
                        column=anchor[1] if anchor else None,
                        external_target=external_target,
                        read_error=read_error,
                    ))

            vml_controls = _vml_form_controls(
                package, relationships, names,
                sheet_name=sheet.name,
                sheet_index=sheet.index,
                first_ordinal=control_ordinal,
                existing_shape_ids=active_x_control_shape_ids,
                max_xml_size=max_xml_size,
            )
            controls.extend(vml_controls)
            control_ordinal += len(vml_controls)

            for rel_id, (rel_type, target, external) in relationships.items():
                if rel_type in {"oleObject", "package"} and rel_id not in used_relationship_ids:
                    orphan_relationships.append({
                        "sheet_name": sheet.name, "sheet_part": sheet.part_name,
                        "relationship_id": rel_id, "relationship_type": rel_type,
                        "target": target, "is_external": external,
                    })

        return XlsxManifest(tuple(sheets), tuple(objects), external_count,
                            tuple(controls), tuple(orphan_relationships))


def read_xlsx_controls(
    source, *, max_entries: int = _DEFAULT_MAX_ENTRIES,
    max_total_uncompressed: int = _DEFAULT_MAX_TOTAL_UNCOMPRESSED,
    max_xml_size: int = _DEFAULT_MAX_XML_PART,
    max_worksheet_xml_size: int | None = None,
    max_blob_size: int = _DEFAULT_MAX_BLOB_PART,
    include_blobs: bool = True,
) -> tuple[XlsxControl, ...]:
    """Return raw/static control records using the same package safety limits."""
    return read_xlsx_manifest(
        source, max_entries=max_entries,
        max_total_uncompressed=max_total_uncompressed,
        max_xml_size=max_xml_size,
        max_worksheet_xml_size=max_worksheet_xml_size,
        max_blob_size=max_blob_size, include_blobs=include_blobs,
    ).controls
