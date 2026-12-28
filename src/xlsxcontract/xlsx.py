"""Database-neutral XLSX inventory producer implementing the CatalogSink contract."""
from __future__ import annotations
import hashlib
import io
from dataclasses import asdict
from pathlib import Path
from typing import Any
from .model import (
    CfbContainerRecord, CfbDirectoryRecord, CfbStorageRecord, CfbStreamRecord,
    CellRecord, ControlRecord, DiagnosticRecord, EmbeddedObjectRecord,
    InventoryOptions, InventoryReport, PackagePartRecord, RelationshipRecord,
    SheetRecord, SourceRecord, StructureRecord, CatalogSink,
)

def _snapshot_source(
    source: Any,
    *,
    storage: str = "memory",
    directory: str | Path | None = None,
) -> tuple[bytes | None, str | None, int, str, str | None]:
    """Create an immutable source snapshot and hash it in bounded chunks if file-backed."""
    if storage not in {"memory", "file"}:
        raise ValueError("source_storage must be 'memory' or 'file'")

    file_name: str | None = None
    if isinstance(source, (str, Path)):
        source_path = Path(source).expanduser()
        file_name = source_path.name
    elif hasattr(source, "read"):
        name = getattr(source, "name", None)
        file_name = Path(str(name)).name if isinstance(name, (str, Path)) else None
    elif not isinstance(source, (bytes, bytearray, memoryview)):
        raise TypeError("source must be bytes-like, a filesystem path, or a binary file object")

    if storage == "memory":
        if isinstance(source, (bytes, bytearray, memoryview)):
            raw = bytes(source)
        elif isinstance(source, (str, Path)):
            raw = Path(source).expanduser().read_bytes()
        else:
            position = None
            try:
                position = source.tell()
            except (AttributeError, OSError):
                pass
            raw = source.read()
            if position is not None:
                try:
                    source.seek(position)
                except (AttributeError, OSError):
                    pass
            if not isinstance(raw, (bytes, bytearray, memoryview)):
                raise TypeError("file-like source must return bytes")
            raw = bytes(raw)
        digest = hashlib.sha256(raw).hexdigest()
        return raw, file_name, len(raw), digest, None

    if directory is None:
        raise ValueError("source_directory is required when source_storage='file'")
    target_directory = Path(directory)
    target_directory.mkdir(parents=True, exist_ok=True)
    snapshot_path = target_directory / "source_snapshot.xlsx"
    digest = hashlib.sha256()
    byte_size = 0

    owned_stream = None
    original_position = None
    if isinstance(source, (bytes, bytearray, memoryview)):
        reader = io.BytesIO(bytes(source))
    elif isinstance(source, (str, Path)):
        owned_stream = Path(source).expanduser().open("rb")
        reader = owned_stream
    else:
        reader = source
        try:
            original_position = reader.tell()
        except (AttributeError, OSError):
            pass

    try:
        with snapshot_path.open("wb") as output:
            while True:
                chunk = reader.read(1024 * 1024)
                if not chunk:
                    break
                if not isinstance(chunk, (bytes, bytearray, memoryview)):
                    raise TypeError("file-like source must return bytes")
                chunk = bytes(chunk)
                output.write(chunk)
                digest.update(chunk)
                byte_size += len(chunk)
    finally:
        if owned_stream is not None:
            owned_stream.close()
        elif original_position is not None:
            try:
                reader.seek(original_position)
            except (AttributeError, OSError):
                pass

    return None, file_name, byte_size, digest.hexdigest(), str(snapshot_path)

def _column_name(number: int) -> str:
    result = ""
    while number > 0:
        number, remainder = divmod(number - 1, 26)
        result = chr(65 + remainder) + result
    return result

def _error_text(*values: str | None) -> str | None:
    parts = [value for value in values if value]
    return "; ".join(parts) if parts else None

def _diagnostic(source_id: str, scope: str, record_id: str, code: str, message: str, severity: str = "warning"):
    key = hashlib.sha256(f"{scope}\0{record_id}\0{code}\0{message}".encode("utf-8")).hexdigest()[:20]
    return DiagnosticRecord(source_id, key, scope, record_id, severity, code, message)

def write_xlsx_inventory(
    source: Any,
    sink: CatalogSink,
    *,
    options: InventoryOptions | None = None,
    source_id: str | None = None,
    source_storage: str = "memory",
    source_directory: str | Path | None = None,
) -> InventoryReport:
    """Write an XLSX inventory to any transactional sink; no database is imported.

    Package parts own their original BLOBs. Object and control records refer to
    package parts by name instead of carrying duplicate binary payloads.
    """
    from xlsxopc import read_xlsx_manifest, read_xlsx_objects, read_xlsx_sheets
    from xlsxopc.package_catalog import (
        iter_xlsx_cells, iter_xlsx_structures, read_xlsx_package_parts,
        read_xlsx_relationships,
    )

    options = options or InventoryOptions()
    if not isinstance(options, InventoryOptions):
        raise TypeError("options must be an InventoryOptions instance")
    if not isinstance(options.include_package_part_blobs, bool):
        raise TypeError("include_package_part_blobs must be boolean")
    source_blob, file_name, source_size, source_sha256, source_path = _snapshot_source(
        source, storage=source_storage, directory=source_directory
    )
    parser_source = source_path if source_path is not None else source_blob
    stable_source_id = source_sha256 if source_id is None else source_id
    if not isinstance(stable_source_id, str) or not stable_source_id.strip():
        raise ValueError("source_id must be a non-empty string")
    common = {
        "max_entries": options.max_entries,
        "max_total_uncompressed": options.max_total_uncompressed,
        "max_xml_size": options.max_xml_size,
    }

    # Complete the source-side inventory before opening a destination transaction.
    parts = read_xlsx_package_parts(
        parser_source, **common, max_part_size=options.max_part_size,
        include_blobs=options.include_package_part_blobs,
    )
    manifest = read_xlsx_manifest(
        io.BytesIO(source_blob) if source_blob is not None else parser_source, **common, include_blobs=False,
    )
    sheets = read_xlsx_sheets(parser_source, **common)
    # Keep the large worksheet and XML catalogs lazy. Each record is emitted
    # to the destination as its underlying XML element closes.
    cells = iter_xlsx_cells(parser_source, manifest.sheets, **common)
    structures = iter_xlsx_structures(
        parser_source, **common, max_total_elements=options.max_structure_elements,
    )
    relationships = read_xlsx_relationships(parser_source, **common)
    objects = read_xlsx_objects(
        parser_source, **common, max_object_size=options.max_object_size,
    )

    source_record = SourceRecord(
        source_id=stable_source_id, file_name=file_name, byte_size=source_size,
        sha256=source_sha256, raw_blob=source_blob, source_path=source_path,
    )
    part_records = tuple(PackagePartRecord(
        source_id=stable_source_id, part_name=item.part_name,
        content_type=item.content_type, compression=item.compression,
        compressed_size=item.compressed_size, byte_size=item.size, crc32=item.crc32,
        sha256=item.sha256, raw_blob=item.raw_blob, read_status=item.read_status,
        read_error=item.read_error,
    ) for item in parts)
    parts_by_name = {item.part_name: item for item in part_records}

    sheet_records = tuple(SheetRecord(
        stable_source_id, item.index, item.name, item.sheet_id, item.state,
        item.relationship_id, item.relationship_type, item.part_name,
    ) for item in sheets)
    relationship_records = tuple(RelationshipRecord(
        stable_source_id, index, item.relationship_part, item.source_part,
        item.relationship_id, item.relationship_type, item.target, item.target_mode,
        item.is_external, item.resolved_target, item.read_status, item.read_error,
    ) for index, item in enumerate(relationships, 1))
    def _cell_records():
        for item in cells:
            yield CellRecord(
                stable_source_id, item.sheet_index, item.sheet_name, item.sheet_part,
                item.cell_ref, item.row, item.column, item.cell_type, item.style_id,
                item.formula, dict(item.formula_attributes), item.has_formula,
                item.value_raw, item.value_text, item.shared_string_index, item.has_inline_string,
            )

    def _structure_records():
        incomplete_names = {
            "xml_part_skipped_size_limit", "xml_part_parse_error",
            "xml_structure_catalog_truncated", "xml_structure_total_limit_reached",
        }
        for item in structures:
            if item.element_name in incomplete_names:
                key = f"{item.source_part}#{item.ordinal}"
                diagnostics.append(_diagnostic(
                    stable_source_id, "xml_structure", key,
                    item.element_name, item.text or item.element_name,
                ))
                incomplete_reasons.append("one_or_more_xml_structure_parts_incomplete")
            yield StructureRecord(
                stable_source_id, item.source_part, item.sheet_index, item.sheet_name,
                item.ordinal, item.element_path, item.element_name, dict(item.attributes),
                item.text, item.relationship_id, item.relationship_target,
                item.relationship_external,
            )

    cell_records = _cell_records()
    structure_records = _structure_records()

    placements = {}
    sheet_parts = {item.index: item.part_name for item in manifest.sheets}
    for item in manifest.objects:
        source_part = sheet_parts.get(item.sheet_index)
        if source_part and item.relationship_id:
            placements[(source_part, item.relationship_id)] = item
    object_by_key = {(item.source_part, item.relationship_id): item for item in objects}
    object_keys = list(dict.fromkeys(list(object_by_key) + list(placements)))
    object_records = []
    for key in object_keys:
        item = object_by_key.get(key)
        placement = placements.get(key)
        target_part = (item.target_part if item else None) or (placement.embedding_part if placement else None)
        part = parts_by_name.get(target_part) if target_part else None
        external = bool(item.is_external if item else (placement.is_external if placement else False))
        status = "external_reference" if external else (
            part.read_status if part else (item.read_status if item else "missing_target")
        )
        error = part.read_error if part else (item.read_error if item else None)
        if item and (part is None or part.read_status != "read") and item.read_status not in {"read", "external"}:
            error = _error_text(error, item.read_error)
        if placement:
            error = _error_text(error, placement.read_error)
        row = placement.row if placement else None
        column = placement.column if placement else None
        cell_reference = item.cell_reference if item else None
        if cell_reference is None and row is not None and column is not None:
            cell_reference = f"{_column_name(column)}{row}"
        object_id = item.object_id if item else (
            "opc-" + hashlib.sha256((key[0] + chr(0) + key[1]).encode("utf-8")).hexdigest()[:16]
        )
        object_records.append(EmbeddedObjectRecord(
            source_id=stable_source_id, object_id=object_id, source_part=key[0],
            relationship_id=key[1],
            relationship_type=(item.relationship_type if item else placement.relationship_type),
            target_part=target_part,
            content_type=(item.content_type if item else (part.content_type if part else None)),
            object_kind=(item.object_kind if item else placement.object_kind),
            sheet_name=(item.sheet_name if item and item.sheet_name else (placement.sheet_name if placement else None)),
            cell_reference=cell_reference, row=row, column=column,
            row_offset=placement.row_offset if placement else 0,
            column_offset=placement.column_offset if placement else 0,
            end_row=placement.end_row if placement else None,
            end_column=placement.end_column if placement else None,
            end_row_offset=placement.end_row_offset if placement else 0,
            end_column_offset=placement.end_column_offset if placement else 0,
            anchor_type=placement.anchor_type if placement else None,
            shape_id=(item.shape_id if item and item.shape_id else (placement.shape_id if placement else None)),
            program_id=(item.program_id if item and item.program_id else (placement.program_id if placement else None)),
            icon_part=placement.icon_part if placement else None, is_external=external,
            external_target=(item.external_target if item else (placement.external_target if placement else None)),
            size_bytes=part.byte_size if part else (item.size_bytes if item else None),
            sha256=part.sha256 if part else (item.sha256 if item else None),
            read_status=status, read_error=error,
        ))
    object_records = tuple(object_records)

    control_records = []
    for item in manifest.controls:
        error = item.read_error
        for part_name in (item.control_part, item.binary_part, item.properties_part):
            if not part_name:
                continue
            part = parts_by_name.get(part_name)
            if part is None:
                error = _error_text(error, f"referenced control part is missing: {part_name}")
            elif part.read_status != "read":
                error = _error_text(error, part.read_error or f"control part not read: {part_name}")
        control_records.append(ControlRecord(
            source_id=stable_source_id, control_id=f"s{item.sheet_index}:{item.ordinal}",
            ordinal=item.ordinal, sheet_index=item.sheet_index, sheet_name=item.sheet_name,
            name=item.name, shape_id=item.shape_id, relationship_id=item.relationship_id,
            control_part=item.control_part, binary_part=item.binary_part,
            properties_part=item.properties_part, control_type=item.control_type,
            row=item.row, column=item.column, external_target=item.external_target,
            fields=dict(item.fields), read_error=error,
        ))
    control_records = tuple(control_records)

    diagnostics = []
    incomplete_reasons = []
    for item in part_records:
        if item.read_status != "read":
            diagnostics.append(_diagnostic(stable_source_id, "package_part", item.part_name,
                item.read_status, item.read_error or f"package part status: {item.read_status}"))
            incomplete_reasons.append("one_or_more_package_parts_not_materialized")
    for item in relationship_records:
        if item.read_status != "read":
            key = f"{item.relationship_part}#{item.ordinal}"
            diagnostics.append(_diagnostic(stable_source_id, "relationship", key,
                item.read_status, item.read_error or f"relationship status: {item.read_status}"))
            incomplete_reasons.append("one_or_more_relationships_invalid_or_unread")
    for item in sheet_records:
        if item.part_name is None or item.part_name not in parts_by_name:
            key = f"sheet:{item.sheet_index}"
            diagnostics.append(_diagnostic(stable_source_id, "sheet", key, "missing_sheet_part",
                f"sheet {item.name!r} has no resolved package part"))
            incomplete_reasons.append("one_or_more_sheet_parts_unresolved")
    for item in object_records:
        if item.read_status not in {"read", "external_reference"}:
            diagnostics.append(_diagnostic(stable_source_id, "embedded_object", item.object_id,
                item.read_status, item.read_error or f"object target status: {item.read_status}"))
            incomplete_reasons.append("one_or_more_embedded_object_targets_unavailable")
        elif item.object_kind == "unknown":
            diagnostics.append(_diagnostic(stable_source_id, "embedded_object", item.object_id,
                "unknown_object_kind", "Object relationship is preserved but has no recognized standard kind.", "info"))
    for item in control_records:
        if item.read_error:
            diagnostics.append(_diagnostic(stable_source_id, "control", item.control_id,
                "control_part_error", item.read_error))
            incomplete_reasons.append("one_or_more_control_parts_unavailable")
    cfb_records = []
    cfb_container_count = 0
    if options.inspect_cfb_parts:
        try:
            from olecore import CFB_MAGIC, read_cfb_catalog
        except ImportError as exc:
            raise ImportError("inspect_cfb_parts=True requires olecore: pip install olecore-xlsx[ole]") from exc
        for part in part_records:
            if part.raw_blob is None or not part.raw_blob.startswith(CFB_MAGIC):
                continue
            cfb_container_count += 1
            try:
                catalog = read_cfb_catalog(part.raw_blob,
                    include_stream_blobs=options.include_cfb_stream_blobs,
                    max_stream_bytes=options.max_cfb_stream_bytes,
                    max_total_stream_bytes=options.max_cfb_total_stream_bytes,
                    max_directory_entries=options.max_cfb_directory_entries)
                cfb_records.append(CfbContainerRecord(stable_source_id, part.part_name,
                    part.byte_size, part.sha256, "catalogued", dict(catalog.container_info),
                    dict(catalog.metadata), tuple(catalog.errors)))
                for entry in catalog.directory_entries:
                    cfb_records.append(CfbDirectoryRecord(stable_source_id, part.part_name,
                        entry.directory_id, entry.path, entry.name, entry.entry_type,
                        entry.entry_type_name, entry.clsid, entry.stream_size, asdict(entry)))
                for storage in catalog.storages:
                    cfb_records.append(CfbStorageRecord(stable_source_id, part.part_name,
                        storage.path, storage.clsid, storage.created, storage.modified,
                        storage.directory_id))
                for stream in catalog.streams:
                    cfb_records.append(CfbStreamRecord(stable_source_id, part.part_name,
                        stream.path, stream.size, stream.sha256, stream.read_status,
                        stream.parse_error, stream.clsid, stream.created, stream.modified,
                        stream.directory_id, stream.blob if options.include_cfb_stream_blobs else None))
                    if stream.read_status != "read":
                        key = part.part_name + "!" + "/".join(stream.path)
                        diagnostics.append(_diagnostic(stable_source_id, "cfb_stream", key,
                            stream.read_status, stream.parse_error or stream.read_status))
                        incomplete_reasons.append("one_or_more_cfb_streams_unavailable")
                incomplete_fields = (
                    "directory_entry_catalog_available",
                    "directory_entry_catalog_complete",
                    "stream_catalog_complete",
                    "stream_content_complete",
                    "sector_chain_catalog_complete",
                    "sector_chain_ownership_audit_complete",
                )
                for field in incomplete_fields:
                    if catalog.metadata.get(field) is False:
                        diagnostics.append(_diagnostic(
                            stable_source_id, "cfb_container", part.part_name,
                            field, f"CFB catalog reports {field}=false",
                        ))
                        incomplete_reasons.append("one_or_more_cfb_catalog_sections_incomplete")
                if catalog.errors:
                    incomplete_reasons.append("one_or_more_cfb_catalog_errors")
            except Exception as exc:
                cfb_records.append(CfbContainerRecord(stable_source_id, part.part_name,
                    part.byte_size, part.sha256, "invalid_or_unread", {}, {}, (str(exc),)))
                diagnostics.append(_diagnostic(stable_source_id, "cfb_container", part.part_name,
                    "invalid_or_unread", str(exc)))
                incomplete_reasons.append("one_or_more_cfb_containers_unread")

    # Stream records in dependency order. Cell and structure generators are
    # consumed exactly once, so peak memory is no longer proportional to the
    # number of populated cells or XML elements.
    sink_started = True
    records_written = 0
    cell_count = 0
    structure_count = 0
    try:
        sink.begin(source_record)
        for group in (part_records, sheet_records, relationship_records):
            for record in group:
                sink.write(record)
                records_written += 1

        for record in cell_records:
            sink.write(record)
            records_written += 1
            cell_count += 1

        for record in structure_records:
            sink.write(record)
            records_written += 1
            structure_count += 1

        for group in (object_records, control_records, tuple(cfb_records)):
            for record in group:
                sink.write(record)
                records_written += 1

        diagnostic_records = tuple(diagnostics)
        for record in diagnostic_records:
            sink.write(record)
            records_written += 1

        sink.commit()
        sink_started = False
    except Exception:
        if sink_started:
            try:
                sink.rollback()
            except Exception:
                pass
        raise

    incomplete_reasons = tuple(dict.fromkeys(incomplete_reasons))
    return InventoryReport(stable_source_id, file_name, source_size, source_sha256,
        len(part_records), len(sheet_records), len(relationship_records), cell_count,
        structure_count, len(object_records), len(control_records), cfb_container_count,
        records_written, len(diagnostic_records), not incomplete_reasons, incomplete_reasons)
