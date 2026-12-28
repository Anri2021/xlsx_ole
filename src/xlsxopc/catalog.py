"""Parser-free XLSX/OPC package, sheet, relationship and object inventory.

This module only interprets ZIP, XML, Content Types and OPC Relationships.
It never opens, decodes, or rewrites the payload of an embedded object.
"""
from __future__ import annotations

import hashlib
import io
import posixpath
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path
from urllib.parse import unquote

from .model import XlsxObjectBlob, XlsxObjectRecord, XlsxSheetRecord


class XlsxOpcError(ValueError):
    """Invalid or unsafe XLSX/OPC package."""


_NON_OBJECT_RELATIONSHIPS = {
    "officedocument", "worksheet", "chartsheet", "styles", "sharedstrings",
    "theme", "calcchain", "extendedproperties", "coreproperties",
    "extended-properties", "core-properties",
    "customxml", "metadata", "sheetmetadata", "person",
}


def _source_bytes(source) -> bytes:
    if isinstance(source, (bytes, bytearray, memoryview)):
        return bytes(source)
    if isinstance(source, (str, Path)):
        return Path(source).read_bytes()
    if hasattr(source, "read"):
        position = None
        try:
            position = source.tell()
        except (AttributeError, OSError):
            pass
        data = source.read()
        if position is not None:
            try:
                source.seek(position)
            except (AttributeError, OSError):
                pass
        if not isinstance(data, (bytes, bytearray, memoryview)):
            raise TypeError("file-like source must return bytes")
        return bytes(data)
    raise TypeError("source must be bytes-like, a path, or a binary file object")


def _local(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def _attr(node, name: str):
    return next((value for key, value in node.attrib.items() if _local(key) == name), None)


def _resolve(source_part: str, target: str) -> str | None:
    decoded = unquote(target)
    resolved = posixpath.normpath(
        decoded.lstrip("/") if decoded.startswith("/")
        else posixpath.join(posixpath.dirname(source_part), decoded)
    )
    if resolved in ("", ".", "..") or resolved.startswith("../") or resolved.startswith("/"):
        return None
    if "\\" in resolved or "\x00" in resolved:
        return None
    return resolved


def _rels_name(source_part: str) -> str:
    if not source_part:
        return "_rels/.rels"
    directory, base = posixpath.split(source_part)
    return posixpath.join(directory, "_rels", base + ".rels")


def _source_for_rels(rels_part: str) -> str:
    if rels_part == "_rels/.rels":
        return ""
    marker = "/_rels/"
    if marker not in rels_part or not rels_part.endswith(".rels"):
        return ""
    prefix, tail = rels_part.split(marker, 1)
    return posixpath.join(prefix, tail[:-5])


def _read_xml(package: zipfile.ZipFile, name: str, max_xml_size: int):
    info = package.getinfo(name)
    if info.file_size > max_xml_size:
        raise XlsxOpcError(f"XML part exceeds max_xml_size: {name}")
    try:
        return ET.fromstring(package.read(info))
    except (ET.ParseError, OSError, RuntimeError) as exc:
        raise XlsxOpcError(f"invalid XML part: {name}") from exc


def _content_types(package: zipfile.ZipFile, names: set[str], max_xml_size: int):
    defaults, overrides = {}, {}
    if "[Content_Types].xml" not in names:
        return {}
    root = _read_xml(package, "[Content_Types].xml", max_xml_size)
    for node in root:
        kind = _local(node.tag)
        if kind == "Default" and node.get("Extension") and node.get("ContentType"):
            defaults[node.get("Extension").casefold()] = node.get("ContentType")
        elif kind == "Override" and node.get("PartName") and node.get("ContentType"):
            overrides[node.get("PartName").lstrip("/")] = node.get("ContentType")
    result = {}
    for name in names:
        if name in overrides:
            result[name] = overrides[name]
        else:
            ext = name.rsplit(".", 1)[-1].casefold() if "." in name else ""
            if ext in defaults:
                result[name] = defaults[ext]
    return result


def _validate_names(package: zipfile.ZipFile, max_entries: int, max_total_uncompressed: int):
    if not isinstance(max_entries, int) or isinstance(max_entries, bool) or max_entries < 1:
        raise ValueError("max_entries must be a positive integer")
    if not isinstance(max_total_uncompressed, int) or isinstance(max_total_uncompressed, bool) or max_total_uncompressed < 1:
        raise ValueError("max_total_uncompressed must be a positive integer")
    infos = package.infolist()
    if len(infos) > max_entries:
        raise XlsxOpcError(f"ZIP member count exceeds max_entries ({len(infos)} > {max_entries})")
    total, names, normalized_names = 0, set(), set()
    for info in infos:
        name = info.filename
        if not name or name.startswith("/") or "\\" in name or "\x00" in name:
            raise XlsxOpcError(f"invalid OPC part name: {name!r}")
        normalized = name.rstrip("/")
        if any(part in ("", ".", "..") for part in normalized.split("/")):
            raise XlsxOpcError(f"non-canonical OPC part name: {name!r}")
        if name in names or normalized in normalized_names:
            raise XlsxOpcError(f"duplicate or colliding OPC part name: {name!r}")
        names.add(name)
        normalized_names.add(normalized)
        total += info.file_size
        if total > max_total_uncompressed:
            raise XlsxOpcError("ZIP uncompressed size exceeds max_total_uncompressed")
    return infos, names


def read_xlsx_sheets(source, *, max_entries=100_000,
                     max_total_uncompressed=512 * 1024 * 1024,
                     max_xml_size=16 * 1024 * 1024) -> tuple[XlsxSheetRecord, ...]:
    """Read all workbook sheet declarations, including chart sheets and hidden sheets."""
    raw = _source_bytes(source)
    with zipfile.ZipFile(io.BytesIO(raw)) as package:
        _, names = _validate_names(package, max_entries, max_total_uncompressed)
        content_types = _content_types(package, names, max_xml_size)
        workbook_part = "xl/workbook.xml"
        root_rels = "_rels/.rels"
        if root_rels in names:
            root = _read_xml(package, root_rels, max_xml_size)
            for rel in root:
                if _local(rel.tag) == "Relationship" and rel.get("Type", "").endswith("/officeDocument"):
                    if rel.get("TargetMode", "").casefold() != "external":
                        workbook_part = _resolve("", rel.get("Target", "")) or workbook_part
                        break
        rels = {}
        rels_part = _rels_name(workbook_part)
        if rels_part in names:
            root = _read_xml(package, rels_part, max_xml_size)
            rels = {node.get("Id"): node for node in root if _local(node.tag) == "Relationship" and node.get("Id")}
        workbook = _read_xml(package, workbook_part, max_xml_size)
        sheets_node = next((node for node in workbook if _local(node.tag) == "sheets"), None)
        records = []
        for index, node in enumerate(list(sheets_node) if sheets_node is not None else [], 1):
            if _local(node.tag) != "sheet":
                continue
            rid = _attr(node, "id")
            rel = rels.get(rid)
            rel_type = rel.get("Type") if rel is not None else None
            target = rel.get("Target") if rel is not None else None
            external = rel is not None and rel.get("TargetMode", "").casefold() == "external"
            part = _resolve(workbook_part, target) if target and not external else None
            records.append(XlsxSheetRecord(
                index=index, name=node.get("name", ""),
                sheet_id=node.get("sheetId"), state=node.get("state", "visible"),
                relationship_id=rid, relationship_type=rel_type,
                part_name=part,
            ))
        return tuple(records)


def read_xlsx_objects(source, *, max_entries=100_000,
                      max_total_uncompressed=512 * 1024 * 1024,
                      max_xml_size=16 * 1024 * 1024,
                      max_object_size: int | None = None) -> tuple[XlsxObjectRecord, ...]:
    """Catalog object-bearing OPC relationships without parsing target payloads.

    Unknown relationship targets are retained as kind='unknown'. External
    targets are represented as references and are never fetched.
    """
    if max_object_size is not None and (
        not isinstance(max_object_size, int) or isinstance(max_object_size, bool)
        or max_object_size < 1
    ):
        raise ValueError("max_object_size must be a positive integer or None")
    raw = _source_bytes(source)
    with zipfile.ZipFile(io.BytesIO(raw)) as package:
        infos, names = _validate_names(package, max_entries, max_total_uncompressed)
        content_types = _content_types(package, names, max_xml_size)
        sheet_records = read_xlsx_sheets(
            raw, max_entries=max_entries,
            max_total_uncompressed=max_total_uncompressed, max_xml_size=max_xml_size,
        )
        sheet_by_part = {sheet.part_name: sheet for sheet in sheet_records if sheet.part_name}
        part_sheet_context = {}
        for sheet in sheet_records:
            if not sheet.part_name:
                continue
            sheet_rels_part = _rels_name(sheet.part_name)
            if sheet_rels_part not in names:
                continue
            try:
                sheet_rels_root = _read_xml(package, sheet_rels_part, max_xml_size)
            except XlsxOpcError:
                continue
            for rel in sheet_rels_root:
                if _local(rel.tag) != "Relationship":
                    continue
                rel_type = (rel.get("Type") or "").rstrip("/").rsplit("/", 1)[-1].casefold()
                if rel_type not in {"drawing", "vmldrawing"}:
                    continue
                if rel.get("TargetMode", "").casefold() == "external":
                    continue
                part = _resolve(sheet.part_name, rel.get("Target", ""))
                if part:
                    part_sheet_context[part] = sheet.name
        records = []
        seen = set()
        for info in infos:
            rels_part = info.filename
            if info.is_dir() or not rels_part.endswith(".rels"):
                continue
            source_part = _source_for_rels(rels_part)
            if info.file_size > max_xml_size:
                continue
            try:
                root = ET.fromstring(package.read(info))
            except (ET.ParseError, OSError, RuntimeError):
                continue
            source_root = None
            if source_part in names and source_part.casefold().endswith((".xml", ".vml")):
                try:
                    source_root = _read_xml(package, source_part, max_xml_size)
                except (KeyError, XlsxOpcError):
                    source_root = None
            sheet = sheet_by_part.get(source_part)
            source_nodes = list(source_root.iter()) if source_root is not None else []
            for rel in root:
                if _local(rel.tag) != "Relationship":
                    continue
                rid, rel_type, target = rel.get("Id"), rel.get("Type"), rel.get("Target")
                if not rid or not rel_type or target is None:
                    continue
                external = rel.get("TargetMode", "").casefold() == "external"
                resolved = target if external else _resolve(source_part, target)
                suffix = rel_type.rstrip("/").rsplit("/", 1)[-1].casefold()
                if suffix in _NON_OBJECT_RELATIONSHIPS:
                    continue
                kind = {
                    "oleobject": "ole_object", "package": "embedded_package",
                    "control": "activex_control", "activexcontrol": "activex_control",
                    "image": "image", "drawing": "drawing", "chart": "chart",
                    "vmldrawing": "vml_drawing",
                }.get(suffix, "external_reference" if external else "unknown")
                target_content_type = content_types.get(resolved) if resolved else None
                if kind == "unknown" and target_content_type:
                    content_type_key = target_content_type.casefold()
                    if "oleobject" in content_type_key:
                        kind = "ole_object"
                    elif "activex" in content_type_key:
                        kind = "activex_control"
                    elif content_type_key.startswith("image/"):
                        kind = "image"
                    elif "chart+xml" in content_type_key:
                        kind = "chart"
                    elif "drawing+xml" in content_type_key:
                        kind = "drawing"
                    elif content_type_key.startswith("application/vnd.openxmlformats-officedocument.") or content_type_key.startswith("application/vnd.ms-"):
                        kind = "embedded_package"
                if kind == "vml_drawing" and resolved in names:
                    try:
                        vml_root = _read_xml(package, resolved, max_xml_size)
                        form_types = {"button", "checkbox", "dialog", "drop", "edit",
                                      "group", "gbox", "label", "list", "radio",
                                      "scroll", "spin"}
                        has_form_control = any(
                            _local(node.tag) == "ClientData"
                            and (node.get("ObjectType") or "").casefold() in form_types
                            for node in vml_root.iter()
                        )
                        kind = "form_control" if has_form_control else "vml_drawing"
                    except (KeyError, XlsxOpcError):
                        kind = "vml_drawing"
                if external:
                    kind = "external_reference"
                if kind == "unknown" and resolved and resolved.startswith("xl/embeddings/"):
                    kind = "embedded_package"
                if kind == "unknown" and resolved and resolved.startswith("xl/activeX/"):
                    kind = "activex_control"
                if kind == "unknown" and resolved and resolved.startswith("xl/media/"):
                    kind = "image"
                if kind == "unknown" and resolved and resolved.startswith("xl/charts/"):
                    kind = "chart"
                if kind == "unknown" and resolved and resolved.startswith("xl/drawings/"):
                    kind = "drawing"
                cell_ref = shape_id = prog_id = None
                if source_nodes:
                    for node in source_nodes:
                        if _attr(node, "id") == rid:
                            cell_ref = node.get("ref") or cell_ref
                            shape_id = node.get("shapeId") or shape_id
                            prog_id = node.get("progId") or prog_id
                key = (source_part, rid)
                if key in seen:
                    continue
                seen.add(key)
                if external:
                    status, error, size, digest = "external", None, None, None
                elif resolved is None:
                    status, error, size, digest = "invalid_target", "relationship target escapes package root", None, None
                elif resolved not in names:
                    status, error, size, digest = "missing_target", f"target part missing: {resolved}", None, None
                else:
                    target_info = package.getinfo(resolved)
                    size = target_info.file_size
                    if max_object_size is not None and size > max_object_size:
                        status = "skipped_size_limit"
                        error = f"object target exceeds max_object_size ({size} > {max_object_size})"
                        digest = None
                    else:
                        status, error = "read", None
                        digest_builder = hashlib.sha256()
                        bytes_read = 0
                        # Hash embedded bytes incrementally; no payload parser
                        # or full-object allocation is used for inventory.
                        with package.open(target_info, "r") as member:
                            while True:
                                chunk = member.read(1024 * 1024)
                                if not chunk:
                                    break
                                bytes_read += len(chunk)
                                digest_builder.update(chunk)
                        if bytes_read != size:
                            raise XlsxOpcError(
                                f"object target length mismatch for {resolved}: "
                                f"{bytes_read} != {size}"
                            )
                        digest = digest_builder.hexdigest()
                records.append(XlsxObjectRecord(
                    object_id="opc-" + hashlib.sha256(
                        f"{source_part}\\0{rid}".encode("utf-8")
                    ).hexdigest()[:16],
                    source_part=source_part, relationship_id=rid,
                    relationship_type=rel_type, target_part=resolved if not external else None,
                    content_type=target_content_type,
                    object_kind=kind,
                    sheet_name=sheet.name if sheet else part_sheet_context.get(source_part),
                    cell_reference=cell_ref, shape_id=shape_id, program_id=prog_id,
                    is_external=external, external_target=target if external else None,
                    size_bytes=size, sha256=digest, read_status=status, read_error=error,
                ))
        return tuple(records)


def read_xlsx_object_blobs(source, *, max_entries=100_000,
                           max_total_uncompressed=512 * 1024 * 1024,
                           max_object_size: int | None = None) -> tuple[XlsxObjectBlob, ...]:
    """Return original target-part bytes for internal object relationships only."""
    if max_object_size is not None and (
        not isinstance(max_object_size, int) or isinstance(max_object_size, bool)
        or max_object_size < 1
    ):
        raise ValueError("max_object_size must be a positive integer or None")
    raw = _source_bytes(source)
    objects = read_xlsx_objects(
        raw, max_entries=max_entries, max_total_uncompressed=max_total_uncompressed,
        max_object_size=max_object_size,
    )
    blobs = []
    with zipfile.ZipFile(io.BytesIO(raw)) as package:
        for item in objects:
            if item.is_external or not item.target_part or item.read_status != "read":
                continue
            info = package.getinfo(item.target_part)
            if max_object_size is not None and info.file_size > max_object_size:
                continue
            blob = package.read(info)
            blobs.append(XlsxObjectBlob(
                object_id=item.object_id, target_part=item.target_part,
                content_type=item.content_type, raw_blob=blob,
                size_bytes=len(blob), sha256=hashlib.sha256(blob).hexdigest(),
            ))
    return tuple(blobs)
