"""Parser-free DuckDB adapter for XLSX worksheets and OPC object references."""
from __future__ import annotations

from dataclasses import dataclass
import hashlib
import io
import json
from datetime import date, datetime, time, timedelta
from decimal import Decimal
from pathlib import Path


@dataclass(frozen=True)
class ConversionReport:
    destination: str
    sheet_count: int
    attachment_count: int
    placed_attachment_count: int
    unplaced_attachment_count: int
    control_count: int = 0
    orphan_relationship_count: int = 0
    nested_object_count: int = 0
    stream_count: int = 0
    storage_count: int = 0
    decoded_format_count: int = 0
    directory_entry_count: int = 0
    sector_chain_anomaly_count: int = 0
    directory_link_anomaly_count: int = 0
    directory_tree_anomaly_count: int = 0
    directory_record_validation_anomaly_count: int = 0
    sector_chain_overlap_anomaly_count: int = 0
    sector_chain_overallocated_count: int = 0
    sector_chain_orphan_allocated_fat_sector_count: int = 0
    sector_chain_orphan_allocated_mini_sector_count: int = 0
    allocation_anomaly_count: int = 0
    source_size_bytes: int = 0
    source_sha256: str | None = None
    source_preserved: bool = True
    package_part_count: int = 0
    package_part_read_count: int = 0
    package_part_skipped_count: int = 0
    structure_record_count: int = 0
    structure_catalog_incomplete_count: int = 0
    relationship_count: int = 0
    relationship_catalog_issue_count: int = 0
    projection_cell_count: int = 0
    projection_row_count: int = 0
    projection_truncated_sheet_count: int = 0
    max_projection_cells: int = 0
    cell_count: int = 0
    formula_cell_count: int = 0
    ole_stream_read_count: int = 0
    ole_stream_skipped_count: int = 0
    attachment_read_error_count: int = 0
    control_read_error_count: int = 0
    parser_error_count: int = 0
    conversion_complete: bool = False
    incomplete_reasons: tuple[str, ...] = ()


def _quote_identifier(value: str) -> str:
    return '"' + value.replace('"', '""') + '"'


def _unique_headers(values, column_count: int) -> list[str]:
    headers = []
    used = set()
    for index in range(column_count):
        value = values[index] if values and index < len(values) else None
        base = str(value).strip() if value not in (None, "") else f"column_{index + 1}"
        candidate = base
        suffix = 2
        while candidate.casefold() in used or candidate.casefold() == "_excel_row":
            candidate = f"{base}_{suffix}"
            suffix += 1
        used.add(candidate.casefold())
        headers.append(candidate)
    return headers


def _infer_sql_type(types):
    types = set(types)
    if not types:
        return "VARCHAR", str
    numeric = {int, float, Decimal}
    if types <= numeric:
        if float in types:
            return "DOUBLE", float
        if Decimal in types:
            return "DECIMAL(38, 12)", lambda value: Decimal(value) if value is not None else None
        return "BIGINT", int
    if types == {bool}:
        return "BOOLEAN", bool
    if types == {datetime}:
        return "TIMESTAMP", lambda value: value
    if types <= {datetime, date} and datetime in types:
        return "TIMESTAMP", lambda value: datetime.combine(value, datetime.min.time()) if type(value) is date else value
    if types == {date}:
        return "DATE", date
    if types == {time}:
        return "TIME", time
    if types == {timedelta}:
        return "INTERVAL", timedelta
    if types == {bytes}:
        return "BLOB", bytes
    if types == {str}:
        return "VARCHAR", str
    return "VARCHAR", lambda value: None if value is None else str(value)


def _add_type(type_sets, row):
    for index, value in enumerate(row):
        if value is not None and index < len(type_sets):
            type_sets[index].add(type(value))


def _snapshot_source(source):
    """Read the exact input workbook bytes once so every reader sees the same package."""
    if isinstance(source, (bytes, bytearray, memoryview)):
        return bytes(source), None
    if isinstance(source, (str, Path)):
        path = Path(source)
        return path.read_bytes(), path.name
    if hasattr(source, "read"):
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
            raise TypeError("source file object must return bytes")
        name = getattr(source, "name", None)
        file_name = Path(str(name)).name if isinstance(name, (str, Path)) else None
        return bytes(raw), file_name
    raise TypeError("source must be bytes-like, a filesystem path, or a binary file object")


def convert_xlsx_to_duckdb(
    source,
    destination,
    *,
    header_row: int | None = 1,
    registry=None,
    ansi_encoding: str | None = None,
    include_stream_blobs: bool = True,
    max_entries: int = 100_000,
    max_total_uncompressed: int = 512 * 1024 * 1024,
    max_xml_size: int = 16 * 1024 * 1024,
    max_blob_size: int = 64 * 1024 * 1024,
    max_part_size: int | None = None,
    max_structure_elements: int = 2_000_000,
    max_projection_cells: int = 5_000_000,
    max_stream_bytes: int | None = None,
    max_total_stream_bytes: int | None = None,
    max_directory_entries: int | None = 100_000,
    max_nesting_depth: int = 1,
    max_nested_bytes: int = 32 * 1024 * 1024,
    signature_registry=None,
    manifest=None,
    attachments=None,
):
    """Convert a workbook to DuckDB while preserving raw OPC object bytes.

    Object relationships are catalogued independently of their payloads.
    No CFB/OLE or vendor-format parser is invoked by this adapter.
    """

    if header_row is not None and (
        not isinstance(header_row, int) or isinstance(header_row, bool) or header_row < 1
    ):
        raise ValueError("header_row must be a positive 1-based row number or None")
    if not isinstance(max_projection_cells, int) or isinstance(max_projection_cells, bool) or max_projection_cells < 1:
        raise ValueError("max_projection_cells must be a positive integer")

    import duckdb
    import openpyxl

    from .mapping import map_attachment
    from xlsxopc.manifest import read_xlsx_manifest
    from xlsxopc.package_catalog import (
        read_xlsx_cells, read_xlsx_package_parts, read_xlsx_structures,
        read_xlsx_relationships,
    )
    from xlsxopc import read_xlsx_objects, read_xlsx_sheets

    source_blob, source_name = _snapshot_source(source)
    source_sha256 = hashlib.sha256(source_blob).hexdigest()
    if manifest is None:
        manifest = read_xlsx_manifest(
            io.BytesIO(source_blob), max_entries=max_entries,
            max_total_uncompressed=max_total_uncompressed,
            max_xml_size=max_xml_size, max_blob_size=max_blob_size,
        )
    package_parts = read_xlsx_package_parts(
        source_blob,
        max_entries=max_entries,
        max_total_uncompressed=max_total_uncompressed,
        max_part_size=max_part_size,
        max_xml_size=max_xml_size,
    )
    cell_records = read_xlsx_cells(
        source_blob,
        manifest.sheets,
        max_entries=max_entries,
        max_total_uncompressed=max_total_uncompressed,
        max_xml_size=max_xml_size,
    )
    structure_records = read_xlsx_structures(
        source_blob,
        max_entries=max_entries,
        max_total_uncompressed=max_total_uncompressed,
        max_xml_size=max_xml_size,
        max_total_elements=max_structure_elements,
    )
    relationship_records = read_xlsx_relationships(
        source_blob,
        max_entries=max_entries,
        max_total_uncompressed=max_total_uncompressed,
        max_xml_size=max_xml_size,
    )
    sheet_catalog_records = read_xlsx_sheets(
        source_blob, max_entries=max_entries,
        max_total_uncompressed=max_total_uncompressed, max_xml_size=max_xml_size,
    )
    embedded_object_records = read_xlsx_objects(
        source_blob, max_entries=max_entries,
        max_total_uncompressed=max_total_uncompressed, max_xml_size=max_xml_size,
    )
    if attachments is None:
        attachments = [(obj, None) for obj in manifest.objects]
    else:
        attachments = list(attachments)
    by_cell = {}
    by_sheet_column = {}
    physical_max_rows: dict[int, int] = {}
    physical_max_columns: dict[int, int] = {}
    for cell in cell_records:
        physical_max_rows[cell.sheet_index] = max(
            physical_max_rows.get(cell.sheet_index, 0), cell.row
        )
        physical_max_columns[cell.sheet_index] = max(
            physical_max_columns.get(cell.sheet_index, 0), cell.column
        )
    # Include physically serialized row and column formatting records, but
    # deliberately ignore the worksheet <dimension> attribute: it is often
    # stale or inflated and must not trigger an unbounded empty-cell scan.
    for item in structure_records:
        if item.sheet_index is None:
            continue
        if item.element_name == "row":
            try:
                physical_max_rows[item.sheet_index] = max(
                    physical_max_rows.get(item.sheet_index, 0),
                    int(item.attributes.get("r", "0")),
                )
            except ValueError:
                pass
        elif item.element_name == "col":
            try:
                physical_max_columns[item.sheet_index] = max(
                    physical_max_columns.get(item.sheet_index, 0),
                    int(item.attributes.get("max", item.attributes.get("min", "0"))),
                )
            except ValueError:
                pass
    attachment_ids = {id(obj): index for index, (obj, _) in enumerate(attachments, 1)}
    attachment_ids_by_sheet: dict[int, tuple[int, int]] = {}
    for obj, _ in attachments:
        if obj.row is not None:
            physical_max_rows[obj.sheet_index] = max(
                physical_max_rows.get(obj.sheet_index, 0), obj.row
            )
        if obj.column is not None:
            physical_max_columns[obj.sheet_index] = max(
                physical_max_columns.get(obj.sheet_index, 0), obj.column
            )
    for obj, parsed in attachments:
        if obj.cell_address is not None:
            key = (obj.sheet_name, obj.row, obj.column)
            by_cell.setdefault(key, []).append((obj, parsed))
            by_sheet_column[(obj.sheet_name, obj.column)] = True

    workbook = openpyxl.load_workbook(io.BytesIO(source_blob), data_only=False, read_only=True)
    connection = duckdb.connect(str(destination))
    placed_count = sum(1 for obj, _ in attachments if obj.cell_address is not None)
    stream_read_count = 0
    stream_skipped_count = 0
    attachment_read_error_count = sum(
        1 for obj, _ in attachments if obj.read_error and not obj.is_external
    )
    control_read_error_count = sum(1 for control in manifest.controls if control.read_error)
    parser_error_count = 0
    try:
        connection.execute("CREATE SCHEMA IF NOT EXISTS _internal")
        # The raw workbook is the canonical lossless record. The sheet tables
        # below are searchable projections and intentionally do not replace it.
        connection.execute(
            """CREATE TABLE _internal.source_workbook(
                id INTEGER PRIMARY KEY, file_name VARCHAR, byte_size UBIGINT,
                sha256 VARCHAR, raw_blob BLOB
            )"""
        )
        connection.execute(
            "INSERT INTO _internal.source_workbook VALUES (1, ?, ?, ?, ?)",
            [source_name, len(source_blob), source_sha256, source_blob],
        )
        connection.execute(
            """CREATE TABLE _internal.xlsx_package_parts(
                id BIGINT, part_name VARCHAR, content_type VARCHAR, compression VARCHAR,
                compressed_size UBIGINT, size_bytes UBIGINT, crc32 UBIGINT,
                sha256 VARCHAR, read_status VARCHAR, read_error VARCHAR, raw_blob BLOB
            )"""
        )
        for part_id, part in enumerate(package_parts, 1):
            connection.execute(
                "INSERT INTO _internal.xlsx_package_parts VALUES (?,?,?,?,?,?,?,?,?,?,?)",
                [
                    part_id, part.part_name, part.content_type, part.compression,
                    part.compressed_size, part.size, part.crc32, part.sha256,
                    part.read_status, part.read_error, part.raw_blob,
                ],
            )
        connection.execute(
            """CREATE TABLE _internal.xlsx_cells(
                id BIGINT, sheet_index INTEGER, sheet_name VARCHAR, sheet_part VARCHAR,
                cell_ref VARCHAR, row_num INTEGER, column_num INTEGER,
                cell_type VARCHAR, style_id INTEGER, formula VARCHAR, has_formula BOOLEAN,
                formula_attributes_json VARCHAR, value_raw VARCHAR, value_text VARCHAR,
                shared_string_index BIGINT, has_inline_string BOOLEAN
            )"""
        )
        for cell_id, cell in enumerate(cell_records, 1):
            connection.execute(
                "INSERT INTO _internal.xlsx_cells VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
                [
                    cell_id, cell.sheet_index, cell.sheet_name, cell.sheet_part,
                    cell.cell_ref, cell.row, cell.column, cell.cell_type,
                    cell.style_id, cell.formula, cell.has_formula,
                    json.dumps(cell.formula_attributes, ensure_ascii=False, sort_keys=True),
                    cell.value_raw, cell.value_text, cell.shared_string_index,
                    cell.has_inline_string,
                ],
            )
        connection.execute(
            """CREATE TABLE _internal.xlsx_structures(
                id BIGINT, source_part VARCHAR, sheet_index INTEGER, sheet_name VARCHAR,
                ordinal BIGINT, element_path VARCHAR, element_name VARCHAR,
                attributes_json VARCHAR, text_value VARCHAR, relationship_id VARCHAR,
                relationship_target VARCHAR, relationship_external BOOLEAN
            )"""
        )
        for structure_id, item in enumerate(structure_records, 1):
            connection.execute(
                "INSERT INTO _internal.xlsx_structures VALUES (?,?,?,?,?,?,?,?,?,?,?,?)",
                [
                    structure_id, item.source_part, item.sheet_index, item.sheet_name,
                    item.ordinal, item.element_path, item.element_name,
                    json.dumps(item.attributes, ensure_ascii=False, sort_keys=True),
                    item.text, item.relationship_id, item.relationship_target,
                    item.relationship_external,
                ],
            )
        connection.execute(
            """CREATE TABLE _internal.xlsx_relationships(
                id BIGINT, relationship_part VARCHAR, source_part VARCHAR,
                relationship_id VARCHAR, relationship_type VARCHAR, target VARCHAR,
                target_mode VARCHAR, is_external BOOLEAN, resolved_target VARCHAR,
                read_status VARCHAR, read_error VARCHAR
            )"""
        )
        for relationship_id, item in enumerate(relationship_records, 1):
            connection.execute(
                "INSERT INTO _internal.xlsx_relationships VALUES (?,?,?,?,?,?,?,?,?,?,?)",
                [
                    relationship_id, item.relationship_part, item.source_part,
                    item.relationship_id, item.relationship_type, item.target,
                    item.target_mode, item.is_external, item.resolved_target,
                    item.read_status, item.read_error,
                ],
            )
        connection.execute(
            """CREATE TABLE _internal.xlsx_sheets(
                sheet_index INTEGER, sheet_name VARCHAR, sheet_id VARCHAR,
                state VARCHAR, relationship_id VARCHAR, relationship_type VARCHAR,
                part_name VARCHAR
            )"""
        )
        for item in sheet_catalog_records:
            connection.execute(
                "INSERT INTO _internal.xlsx_sheets VALUES (?,?,?,?,?,?,?)",
                [item.index, item.name, item.sheet_id, item.state,
                 item.relationship_id, item.relationship_type, item.part_name],
            )
        connection.execute(
            """CREATE TABLE _internal.embedded_objects(
                object_id VARCHAR, source_part VARCHAR, relationship_id VARCHAR,
                relationship_type VARCHAR, target_part VARCHAR, content_type VARCHAR,
                object_kind VARCHAR, sheet_name VARCHAR, cell_reference VARCHAR,
                shape_id VARCHAR, program_id VARCHAR, is_external BOOLEAN,
                external_target VARCHAR, size_bytes BIGINT, sha256 VARCHAR,
                read_status VARCHAR, read_error VARCHAR, row_num INTEGER,
                column_num INTEGER, anchor_type VARCHAR, row_offset BIGINT,
                column_offset BIGINT, end_row INTEGER, end_column INTEGER,
                end_row_offset BIGINT, end_column_offset BIGINT, icon_part VARCHAR
            )"""
        )
        sheet_parts_by_index = {
            sheet.index: sheet.part_name for sheet in manifest.sheets
        }
        manifest_objects_by_relationship = {}
        for obj in manifest.objects:
            source_part = sheet_parts_by_index.get(obj.sheet_index)
            if source_part and obj.relationship_id:
                manifest_objects_by_relationship[(source_part, obj.relationship_id)] = obj
        for item in embedded_object_records:
            placement = manifest_objects_by_relationship.get(
                (item.source_part, item.relationship_id)
            )
            cell_reference = item.cell_reference
            shape_id = item.shape_id
            program_id = item.program_id
            sheet_name = item.sheet_name
            if placement is not None:
                sheet_name = sheet_name or placement.sheet_name
                shape_id = shape_id or placement.shape_id
                program_id = program_id or placement.program_id
                if cell_reference is None and placement.row and placement.column:
                    cell_reference = (
                        f"{openpyxl.utils.get_column_letter(placement.column)}"
                        f"{placement.row}"
                    )
            connection.execute(
                "INSERT INTO _internal.embedded_objects VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
                [item.object_id, item.source_part, item.relationship_id,
                 item.relationship_type, item.target_part, item.content_type,
                 item.object_kind, sheet_name, cell_reference,
                 shape_id, program_id, item.is_external,
                 item.external_target, item.size_bytes, item.sha256,
                 item.read_status, item.read_error,
                 placement.row if placement is not None else None,
                 placement.column if placement is not None else None,
                 placement.anchor_type if placement is not None else None,
                 placement.row_offset if placement is not None else None,
                 placement.column_offset if placement is not None else None,
                 placement.end_row if placement is not None else None,
                 placement.end_column if placement is not None else None,
                 placement.end_row_offset if placement is not None else None,
                 placement.end_column_offset if placement is not None else None,
                 placement.icon_part if placement is not None else None],
            )
        connection.execute(
            """CREATE TABLE _internal.controls(
                id BIGINT, sheet_name VARCHAR, sheet_index INTEGER, name VARCHAR,
                shape_id VARCHAR, relationship_id VARCHAR, control_type VARCHAR,
                control_part VARCHAR, binary_part VARCHAR, properties_part VARCHAR,
                row_num INTEGER, column_num INTEGER, external_target VARCHAR,
                raw_control BLOB, raw_binary BLOB, raw_properties BLOB,
                fields_json VARCHAR, read_error VARCHAR
            )"""
        )
        for control in manifest.controls:
            connection.execute(
                "INSERT INTO _internal.controls VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
                [
                    control.ordinal, control.sheet_name, control.sheet_index, control.name,
                    control.shape_id, control.relationship_id, control.control_type,
                    control.control_part, control.binary_part, control.properties_part,
                    control.row, control.column, control.external_target,
                    control.raw_control, control.raw_binary, control.raw_properties,
                    json.dumps(control.fields, ensure_ascii=False, sort_keys=True, default=str),
                    control.read_error,
                ],
            )
        connection.execute(
            """CREATE TABLE _internal.orphan_relationships(
                sheet_name VARCHAR, sheet_part VARCHAR, relationship_id VARCHAR,
                relationship_type VARCHAR, target VARCHAR, is_external BOOLEAN
            )"""
        )
        for relation in manifest.orphan_relationships:
            connection.execute(
                "INSERT INTO _internal.orphan_relationships VALUES (?,?,?,?,?,?)",
                [
                    relation.get("sheet_name"), relation.get("sheet_part"),
                    relation.get("relationship_id"), relation.get("relationship_type"),
                    relation.get("target"), relation.get("is_external"),
                ],
            )
        connection.execute(
            """CREATE TABLE _internal.ole_directory_entries(
                id BIGINT, attachment_id BIGINT, directory_id BIGINT, directory_path VARCHAR,
                name VARCHAR, raw_name BLOB, name_length INTEGER, entry_type INTEGER,
                entry_type_name VARCHAR, color INTEGER, color_name VARCHAR,
                left_sibling_id BIGINT, right_sibling_id BIGINT, child_id BIGINT,
                clsid VARCHAR, state_bits BIGINT, created_filetime UBIGINT,
                modified_filetime UBIGINT, start_sector UBIGINT, stream_size UBIGINT,
                stream_size_low UBIGINT, stream_size_high UBIGINT,
                is_referenced BOOLEAN, parse_error VARCHAR, link_errors_json VARCHAR, validation_errors_json VARCHAR,
                sector_chain_overlap_errors_json VARCHAR, is_mini_stream BOOLEAN, sector_chain_kind VARCHAR,
                sector_chain_json VARCHAR, sector_chain_expected_count BIGINT,
                sector_chain_file_offsets_json VARCHAR, sector_chain_status VARCHAR,
                sector_chain_mapping_status VARCHAR
            )"""
        )
        connection.execute(
            """CREATE TABLE _internal.ole_allocation_anomalies(
                id BIGINT, attachment_id BIGINT, anomaly_code VARCHAR,
                chain_kind VARCHAR, sector_id BIGINT, directory_id BIGINT,
                details_json VARCHAR
            )"""
        )
        connection.execute(
            """CREATE TABLE _internal.ole_streams(
                id BIGINT, attachment_id BIGINT, directory_id BIGINT, stream_path VARCHAR,
                size_bytes BIGINT, clsid VARCHAR, created TIMESTAMP, modified TIMESTAMP,
                sha256 VARCHAR, read_status VARCHAR, parse_error VARCHAR, stream_blob BLOB
            )"""
        )
        connection.execute(
            """CREATE TABLE _internal.ole_storages(
                id BIGINT, attachment_id BIGINT, directory_id BIGINT, storage_path VARCHAR,
                clsid VARCHAR, created TIMESTAMP, modified TIMESTAMP
            )"""
        )
        connection.execute(
            """CREATE TABLE _internal.ole_decoded_formats(
                id BIGINT, attachment_id BIGINT, format_id VARCHAR, decoder_id VARCHAR,
                status VARCHAR, priority INTEGER, name VARCHAR, text VARCHAR,
                source_streams_json VARCHAR, fields_json VARCHAR, payload_blob BLOB
            )"""
        )
        connection.execute(
            """CREATE TABLE _internal.nested_objects(
                id BIGINT, parent_attachment_id BIGINT, object_id VARCHAR,
                parent_object_id VARCHAR, storage_path VARCHAR, nesting_level INTEGER,
                object_kind VARCHAR, clsid VARCHAR, name VARCHAR, text VARCHAR,
                format_id VARCHAR, parse_status VARCHAR, raw_blob BLOB, payload_blob BLOB,
                source_moniker_kind VARCHAR, source_moniker_hint VARCHAR,
                decoder_id VARCHAR, source_streams_json VARCHAR, fields_json VARCHAR
            )"""
        )
        nested_object_count = 0
        stream_count = 0
        storage_count = 0
        decoded_format_count = 0
        directory_entry_count = 0
        sector_chain_anomaly_count = 0
        directory_link_anomaly_count = 0
        directory_tree_anomaly_count = 0
        directory_record_validation_anomaly_count = 0
        sector_chain_overlap_anomaly_count = 0
        sector_chain_overallocated_count = 0
        sector_chain_orphan_allocated_fat_sector_count = 0
        sector_chain_orphan_allocated_mini_sector_count = 0
        allocation_anomaly_count = 0
        allocation_anomaly_insert = "INSERT INTO _internal.ole_allocation_anomalies VALUES (?,?,?,?,?,?,?)"
        directory_insert = "INSERT INTO _internal.ole_directory_entries VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)"
        stream_insert = "INSERT INTO _internal.ole_streams VALUES (?,?,?,?,?,?,?,?,?,?,?,?)"
        storage_insert = "INSERT INTO _internal.ole_storages VALUES (?,?,?,?,?,?,?)"
        decoded_insert = "INSERT INTO _internal.ole_decoded_formats VALUES (?,?,?,?,?,?,?,?,?,?,?)"
        nested_insert = "INSERT INTO _internal.nested_objects VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)"
        def store_nested(items, attachment_id):
            nonlocal nested_object_count
            for nested in items:
                nested_object_count += 1
                decoded_moniker = (nested.source_moniker or {}).get("decoded", {})
                connection.execute(
                    nested_insert,
                    [
                        nested_object_count, attachment_id, nested.object_id,
                        nested.parent_object_id, "/".join(nested.storage_path),
                        nested.nesting_level, nested.object_kind, nested.clsid,
                        nested.name, nested.text, nested.format_id, nested.status,
                        nested.raw_blob, nested.payload_blob,
                        decoded_moniker.get("kind"), decoded_moniker.get("display_hint"),
                        nested.fields.get("decoder_id"),
                        json.dumps(nested.fields.get("source_streams", []), ensure_ascii=False, default=str),
                        json.dumps(nested.fields, ensure_ascii=False, sort_keys=True, default=str),
                    ],
                )
                store_nested(nested.nested_objects, attachment_id)

        for attachment_id, (_, parsed) in enumerate(attachments, 1):
            if parsed is None:
                continue
            for entry in parsed.directory_entries:
                directory_entry_count += 1
                
                connection.execute(
                    directory_insert,
                    [
                        directory_entry_count, attachment_id, entry.directory_id,
                        "/".join(entry.path) if entry.path is not None else None,
                        entry.name, entry.raw_name, entry.name_length, entry.entry_type,
                        entry.entry_type_name, entry.color, entry.color_name,
                        entry.left_sibling_id, entry.right_sibling_id, entry.child_id,
                        entry.clsid, entry.state_bits, entry.created_filetime,
                        entry.modified_filetime, entry.start_sector, entry.stream_size,
                        entry.stream_size_low, entry.stream_size_high,
                        entry.is_referenced, entry.parse_error,
                        json.dumps(entry.link_errors), json.dumps(entry.validation_errors),
                        json.dumps(entry.sector_chain_overlap_errors), entry.is_mini_stream, entry.sector_chain_kind,
                        json.dumps(entry.sector_chain), entry.sector_chain_expected_count,
                        json.dumps(entry.sector_chain_file_offsets), entry.sector_chain_status,
                        entry.sector_chain_mapping_status,
                    ],
                )
            sector_chain_anomaly_count += int(parsed.metadata.get("sector_chain_anomaly_count", 0))
            sector_chain_overlap_anomaly_count += int(parsed.metadata.get("sector_chain_overlap_anomaly_count", 0))
            sector_chain_overallocated_count += int(parsed.metadata.get("sector_chain_overallocated_count", 0))
            sector_chain_orphan_allocated_fat_sector_count += int(
                parsed.metadata.get("sector_chain_orphan_allocated_fat_sector_count", 0)
            )
            sector_chain_orphan_allocated_mini_sector_count += int(
                parsed.metadata.get("sector_chain_orphan_allocated_mini_sector_count", 0)
            )
            for anomaly in parsed.metadata.get("sector_chain_ownership_anomalies", ()):
                allocation_anomaly_count += 1
                connection.execute(
                    allocation_anomaly_insert,
                    [
                        allocation_anomaly_count, attachment_id,
                        anomaly.get("code"), anomaly.get("chain_kind"),
                        anomaly.get("sector_id"), anomaly.get("directory_id"),
                        json.dumps(anomaly, ensure_ascii=False, sort_keys=True, default=str),
                    ],
                )
            directory_link_anomaly_count += int(parsed.metadata.get("directory_link_anomaly_count", 0))
            directory_tree_anomaly_count += int(parsed.metadata.get("directory_tree_anomaly_count", 0))
            directory_record_validation_anomaly_count += int(parsed.metadata.get("directory_record_validation_anomaly_count", 0))
            parser_error_count += len(parsed.errors)
            for stream in parsed.streams:
                stream_count += 1
                if stream.read_status == "read" and stream.blob is not None:
                    stream_read_count += 1
                else:
                    stream_skipped_count += 1
                connection.execute(
                    stream_insert,
                    [
                        stream_count, attachment_id, stream.directory_id, "/".join(stream.path),
                        stream.size, stream.clsid, stream.created, stream.modified,
                        stream.sha256, stream.read_status, stream.parse_error, stream.blob,
                    ],
                )
            for storage in parsed.storages:
                storage_count += 1
                connection.execute(
                    storage_insert,
                    [
                        storage_count, attachment_id, storage.directory_id, "/".join(storage.path),
                        storage.clsid, storage.created, storage.modified,
                    ],
                )
            for item in parsed.decoded_formats:
                decoded_format_count += 1
                connection.execute(
                    decoded_insert,
                    [
                        decoded_format_count, attachment_id, item.format_id, item.decoder_id,
                        item.status, item.priority, item.name, item.text,
                        json.dumps(item.source_streams, ensure_ascii=False, default=str),
                        json.dumps(item.fields, ensure_ascii=False, sort_keys=True, default=str),
                        item.payload,
                    ],
                )
            # Include first-level objects plus descendants; streams remain
            # independently available in _internal.ole_streams.
            store_nested(parsed.objects, attachment_id)
        connection.execute(
            """CREATE TABLE _internal.attachments(
                id BIGINT, ordinal BIGINT, sheet_name VARCHAR,
                row_num INTEGER, column_num INTEGER, type VARCHAR,
                name VARCHAR, text VARCHAR, program_id VARCHAR,
                relationship_type VARCHAR, external_target VARCHAR,
                is_external BOOLEAN, icon BLOB, raw_blob BLOB,
                payload_blob BLOB, format_id VARCHAR, parse_status VARCHAR,
                read_error VARCHAR, object_kind VARCHAR, shape_id VARCHAR,
                anchor_type VARCHAR, row_offset BIGINT, column_offset BIGINT,
                end_row INTEGER, end_column INTEGER,
                end_row_offset BIGINT, end_column_offset BIGINT
            )"""
        )
        insert_attachment = """INSERT INTO _internal.attachments
            VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)"""
        for attachment_id, (obj, parsed) in enumerate(attachments, 1):
            mapped = map_attachment(obj, parsed, attachment_id)
            connection.execute(
                insert_attachment,
                [
                    mapped.id, obj.ordinal, mapped.sheet_name, mapped.row, mapped.column,
                    mapped.type, mapped.name, mapped.text, mapped.program_id,
                    mapped.relationship_type, mapped.external_target, mapped.is_external,
                    mapped.icon, mapped.blob, mapped.payload_blob, mapped.format,
                    mapped.parse_status, mapped.read_error,
                    mapped.object_kind, mapped.shape_id, mapped.anchor_type,
                    mapped.row_offset, mapped.column_offset, mapped.end_row,
                    mapped.end_column, mapped.end_row_offset, mapped.end_column_offset,
                ],
            )

        projection_remaining = max_projection_cells
        projection_cell_count = 0
        projection_row_count = 0
        projection_truncated_sheet_count = 0
        for sheet_index, worksheet in enumerate(workbook.worksheets, 1):
            column_count = max(1, physical_max_columns.get(sheet_index, 0))
            physical_max_row = physical_max_rows.get(sheet_index, 0)
            header_values = None
            if header_row is not None and physical_max_row >= header_row:
                header_values = next(
                    worksheet.iter_rows(
                        min_row=header_row, max_row=header_row,
                        max_col=column_count, values_only=True,
                    ),
                    None,
                )
            if not column_count:
                column_count = max(1, len(header_values or ()))
            # DuckDB tables require a defined schema even for fully empty sheets.
            column_count = max(1, column_count)
            first_data_row = (header_row + 1) if header_row else 1
            requested_data_rows = max(0, physical_max_row - first_data_row + 1)
            permitted_rows = projection_remaining // column_count
            projected_rows = min(requested_data_rows, permitted_rows)
            projection_truncated = projected_rows < requested_data_rows
            if projection_truncated:
                projection_truncated_sheet_count += 1
            projection_max_row = (
                first_data_row + projected_rows - 1
                if projected_rows > 0 else first_data_row - 1
            )
            projected_cells = projected_rows * column_count
            projection_remaining -= projected_cells
            projection_cell_count += projected_cells
            projection_row_count += projected_rows
            names = _unique_headers(header_values, column_count)
            type_sets = [set() for _ in range(column_count)]

            # First streaming pass infers stable DuckDB column types without
            # retaining the entire worksheet in Python memory. Explicit
            # max_row prevents inflated worksheet dimensions from scanning
            # millions of implicit blank rows.
            if projected_rows:
                for row in worksheet.iter_rows(
                    min_row=first_data_row, max_row=projection_max_row,
                    max_col=column_count, values_only=True,
                ):
                    _add_type(type_sets, row)
            inferred = [_infer_sql_type(types) for types in type_sets]

            table_name = f"sheet_{sheet_index:04d}"
            qualified_table_name = f"_internal.{_quote_identifier(table_name)}"
            definitions = ['"_excel_row" INTEGER']
            nested_object_type = (
                "STRUCT(id BIGINT, type VARCHAR, name VARCHAR, text VARCHAR, "
                "program_id VARCHAR, icon BLOB, raw_blob BLOB, payload_blob BLOB, "
                "format_id VARCHAR, parse_status VARCHAR, relationship_type VARCHAR, "
                "external_target VARCHAR, is_external BOOLEAN)"
            )
            for column_index, name in enumerate(names, 1):
                sql_type = inferred[column_index - 1][0]
                if by_sheet_column.get((worksheet.title, column_index)):
                    column_type = f"STRUCT(value {sql_type}, ole {nested_object_type}[])"
                else:
                    column_type = sql_type
                definitions.append(f"{_quote_identifier(name)} {column_type}")
            connection.execute(
                f"CREATE TABLE {qualified_table_name} ({', '.join(definitions)})"
            )

            placeholders = ",".join(["?"] * (column_count + 1))
            insert_sql = f"INSERT INTO {qualified_table_name} VALUES ({placeholders})"
            batch = []
            batch_size = 500
            for excel_row, row in enumerate(
                worksheet.iter_rows(
                    min_row=first_data_row, max_row=projection_max_row,
                    max_col=column_count, values_only=True,
                ) if projected_rows else (),
                first_data_row,
            ):
                values = list(row) + [None] * max(0, column_count - len(row))
                output = [excel_row]
                for column_index, value in enumerate(values, 1):
                    sql_type, converter = inferred[column_index - 1]
                    if by_sheet_column.get((worksheet.title, column_index)):
                        items = []
                        for obj, parsed in by_cell.get(
                            (worksheet.title, excel_row, column_index), []
                        ):
                            mapped = map_attachment(obj, parsed, attachment_ids[id(obj)])
                            items.append({
                                "id": mapped.id,
                                "type": mapped.type,
                                "name": mapped.name,
                                "text": mapped.text,
                                "program_id": mapped.program_id,
                                "icon": mapped.icon,
                                "raw_blob": mapped.blob,
                                "payload_blob": mapped.payload_blob,
                                "format_id": mapped.format,
                                "parse_status": mapped.parse_status,
                                "relationship_type": mapped.relationship_type,
                                "external_target": mapped.external_target,
                                "is_external": mapped.is_external,
                            })
                        output.append({
                            "value": converter(value) if value is not None else None,
                            "ole": items,
                        })
                    else:
                        output.append(converter(value) if value is not None else None)
                batch.append(output)
                if len(batch) >= batch_size:
                    connection.executemany(insert_sql, batch)
                    batch.clear()
            if batch:
                connection.executemany(insert_sql, batch)

            connection.execute(
                f"CREATE OR REPLACE VIEW main.{_quote_identifier(worksheet.title)} "
                f"AS SELECT * FROM {qualified_table_name}"
            )

        package_part_count = len(package_parts)
        package_part_read_count = sum(1 for part in package_parts if part.raw_blob is not None)
        package_part_skipped_count = package_part_count - package_part_read_count
        structure_incomplete_count = sum(
            1 for item in structure_records
            if item.element_name in {
                "xml_part_skipped_size_limit",
                "xml_part_parse_error",
                "xml_structure_catalog_truncated",
                "xml_structure_total_limit_reached",
            }
        )
        relationship_issue_count = sum(
            1 for item in relationship_records if item.read_status != "read"
        )
        incomplete_reasons = []
        if package_part_skipped_count:
            incomplete_reasons.append("one_or_more_xlsx_package_parts_not_materialized")
        if structure_incomplete_count:
            incomplete_reasons.append("one_or_more_xml_structures_not_fully_catalogued")
        if relationship_issue_count:
            incomplete_reasons.append("one_or_more_opc_relationships_invalid_or_unread")
        if projection_truncated_sheet_count:
            incomplete_reasons.append("one_or_more_worksheet_projections_truncated")
        if attachment_read_error_count:
            incomplete_reasons.append("one_or_more_attachments_have_read_errors")
        if control_read_error_count:
            incomplete_reasons.append("one_or_more_controls_have_read_errors")
        if parser_error_count:
            incomplete_reasons.append("one_or_more_format_parsers_reported_errors")
        if stream_skipped_count:
            incomplete_reasons.append("one_or_more_ole_streams_not_materialized")
        if any(
            parsed is not None and (
                parsed.metadata.get("directory_entry_catalog_truncated")
                or parsed.metadata.get("stream_catalog_complete") is False
                or parsed.metadata.get("stream_content_complete") is False
            )
            for _, parsed in attachments
        ):
            incomplete_reasons.append("one_or_more_cfb_catalogs_are_incomplete")
        conversion_complete = not incomplete_reasons
        connection.execute(
            """CREATE TABLE _internal.conversion_diagnostics(
                metric VARCHAR PRIMARY KEY, value VARCHAR
            )"""
        )
        diagnostics = {
            "conversion_complete": str(conversion_complete).lower(),
            "incomplete_reasons": json.dumps(incomplete_reasons, ensure_ascii=False),
            "source_sha256": source_sha256,
            "package_part_count": str(package_part_count),
            "package_part_read_count": str(package_part_read_count),
            "package_part_skipped_count": str(package_part_skipped_count),
            "structure_record_count": str(len(structure_records)),
            "structure_catalog_incomplete_count": str(structure_incomplete_count),
            "relationship_count": str(len(relationship_records)),
            "embedded_object_count": str(len(embedded_object_records)),
            "sheet_catalog_count": str(len(sheet_catalog_records)),
            "relationship_catalog_issue_count": str(relationship_issue_count),
            "projection_cell_count": str(projection_cell_count),
            "projection_row_count": str(projection_row_count),
            "projection_truncated_sheet_count": str(projection_truncated_sheet_count),
            "max_projection_cells": str(max_projection_cells),
            "cell_count": str(len(cell_records)),
            "formula_cell_count": str(sum(1 for cell in cell_records if cell.has_formula)),
            "attachment_count": str(len(attachments)),
            "attachment_read_error_count": str(attachment_read_error_count),
            "control_read_error_count": str(control_read_error_count),
            "ole_stream_count": str(stream_count),
            "ole_stream_read_count": str(stream_read_count),
            "ole_stream_skipped_count": str(stream_skipped_count),
            "parser_error_count": str(parser_error_count),
        }
        connection.executemany(
            "INSERT INTO _internal.conversion_diagnostics VALUES (?,?)",
            list(diagnostics.items()),
        )

        return ConversionReport(
            destination=str(destination),
            sheet_count=len(workbook.worksheets),
            attachment_count=len(attachments),
            placed_attachment_count=placed_count,
            unplaced_attachment_count=len(attachments) - placed_count,
            control_count=len(manifest.controls),
            orphan_relationship_count=len(manifest.orphan_relationships),
            nested_object_count=nested_object_count,
            stream_count=stream_count,
            storage_count=storage_count,
            decoded_format_count=decoded_format_count,
            directory_entry_count=directory_entry_count,
            sector_chain_anomaly_count=sector_chain_anomaly_count,
            directory_link_anomaly_count=directory_link_anomaly_count,
            directory_tree_anomaly_count=directory_tree_anomaly_count,
            directory_record_validation_anomaly_count=directory_record_validation_anomaly_count,
            sector_chain_overlap_anomaly_count=sector_chain_overlap_anomaly_count,
            sector_chain_overallocated_count=sector_chain_overallocated_count,
            sector_chain_orphan_allocated_fat_sector_count=sector_chain_orphan_allocated_fat_sector_count,
            sector_chain_orphan_allocated_mini_sector_count=sector_chain_orphan_allocated_mini_sector_count,
            allocation_anomaly_count=allocation_anomaly_count,
            source_size_bytes=len(source_blob),
            source_sha256=source_sha256,
            source_preserved=True,
            package_part_count=package_part_count,
            package_part_read_count=package_part_read_count,
            package_part_skipped_count=package_part_skipped_count,
            structure_record_count=len(structure_records),
            structure_catalog_incomplete_count=structure_incomplete_count,
            relationship_count=len(relationship_records),
            relationship_catalog_issue_count=relationship_issue_count,
            projection_cell_count=projection_cell_count,
            projection_row_count=projection_row_count,
            projection_truncated_sheet_count=projection_truncated_sheet_count,
            max_projection_cells=max_projection_cells,
            cell_count=len(cell_records),
            formula_cell_count=sum(1 for cell in cell_records if cell.has_formula),
            ole_stream_read_count=stream_read_count,
            ole_stream_skipped_count=stream_skipped_count,
            attachment_read_error_count=attachment_read_error_count,
            control_read_error_count=control_read_error_count,
            parser_error_count=parser_error_count,
            conversion_complete=conversion_complete,
            incomplete_reasons=tuple(incomplete_reasons),
        )
    finally:
        connection.close()
        workbook.close()
