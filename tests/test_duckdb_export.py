from __future__ import annotations

import hashlib
import xml.etree.ElementTree as ET
import zipfile

import pytest


def _workbook_with_ole(path, embedded_data=None):
    openpyxl = pytest.importorskip("openpyxl")
    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.title = "Data"
    sheet.append(["Row", "Number", "Embedded"])
    sheet.append(["one", 7, "embedded here"])
    sheet.append(["two", 8.5, ""])
    workbook.save(path)

    main_ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    rel_ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    x14_ns = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
    xdr_ns = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
    ET.register_namespace("", main_ns)
    ET.register_namespace("r", rel_ns)
    ET.register_namespace("x14", x14_ns)
    ET.register_namespace("xdr", xdr_ns)

    with zipfile.ZipFile(path, "r") as source:
        entries = {name: source.read(name) for name in source.namelist()}
    root = ET.fromstring(entries["xl/worksheets/sheet1.xml"])
    objects = ET.SubElement(root, f"{{{main_ns}}}oleObjects")
    ole = ET.SubElement(objects, f"{{{main_ns}}}oleObject", {
        "progId": "Package",
        "shapeId": "1025",
        f"{{{rel_ns}}}id": "rIdOle",
    })
    object_properties = ET.SubElement(ole, f"{{{x14_ns}}}objectPr", {
        f"{{{rel_ns}}}id": "rIdIcon",
    })
    anchor = ET.SubElement(object_properties, f"{{{xdr_ns}}}anchor")
    start = ET.SubElement(anchor, f"{{{xdr_ns}}}from")
    ET.SubElement(start, f"{{{xdr_ns}}}col").text = "2"
    ET.SubElement(start, f"{{{xdr_ns}}}colOff").text = "0"
    ET.SubElement(start, f"{{{xdr_ns}}}row").text = "1"
    ET.SubElement(start, f"{{{xdr_ns}}}rowOff").text = "0"
    entries["xl/worksheets/sheet1.xml"] = ET.tostring(root, encoding="utf-8", xml_declaration=True)

    relationship_ns = "http://schemas.openxmlformats.org/package/2006/relationships"
    sheet_rels = ET.Element(f"{{{relationship_ns}}}Relationships")
    ET.SubElement(sheet_rels, f"{{{relationship_ns}}}Relationship", {
        "Id": "rIdOle",
        "Type": f"{rel_ns}/oleObject",
        "Target": "../embeddings/oleObject1.bin",
    })
    ET.SubElement(sheet_rels, f"{{{relationship_ns}}}Relationship", {
        "Id": "rIdIcon",
        "Type": f"{rel_ns}/image",
        "Target": "../media/icon.png",
    })
    entries["xl/worksheets/_rels/sheet1.xml.rels"] = ET.tostring(
        sheet_rels, encoding="utf-8", xml_declaration=True
    )
    entries["xl/embeddings/oleObject1.bin"] = (
        embedded_data if embedded_data is not None else b"%PDF-1.7 test attachment"
    )
    entries["xl/media/icon.png"] = b"PNG icon"

    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as target:
        for name, data in entries.items():
            target.writestr(name, data)


def test_xlsx_to_duckdb_keeps_typed_values_and_ole_list(tmp_path):
    duckdb = pytest.importorskip("duckdb")
    from olecore.duckdb_export import convert_xlsx_to_duckdb

    source = tmp_path / "input.xlsx"
    destination = tmp_path / "output.duckdb"
    _workbook_with_ole(source)
    report = convert_xlsx_to_duckdb(source, destination)

    assert report.attachment_count == 1
    assert report.placed_attachment_count == 1
    assert report.control_count == 0
    assert report.orphan_relationship_count == 0
    assert report.stream_count == 0
    assert report.storage_count == 0
    assert report.decoded_format_count == 0
    assert report.directory_entry_count == 0
    assert report.sector_chain_anomaly_count == 0
    assert report.sector_chain_overlap_anomaly_count == 0
    assert report.sector_chain_overallocated_count == 0
    assert report.sector_chain_orphan_allocated_fat_sector_count == 0
    assert report.sector_chain_orphan_allocated_mini_sector_count == 0
    assert report.allocation_anomaly_count == 0
    assert report.directory_link_anomaly_count == 0
    assert report.directory_tree_anomaly_count == 0
    assert report.directory_record_validation_anomaly_count == 0
    connection = duckdb.connect(str(destination), read_only=True)
    try:
        row = connection.execute(
            'SELECT "Number", "Embedded".value, len("Embedded".ole), '
            '"Embedded".ole[1].format_id, "Embedded".ole[1].raw_blob '
            'FROM main."Data" WHERE "_excel_row" = 2'
        ).fetchone()
        assert row[0] == 7
        assert row[1] == "embedded here"
        assert row[2] == 1
        assert row[3] is None
        assert row[4] == b"%PDF-1.7 test attachment"
        assert connection.execute(
            "SELECT parse_status FROM _internal.attachments"
        ).fetchone()[0] == "raw_preserved"
        assert connection.execute(
            "SELECT object_kind, relationship_type, target_part, sha256, "
            "sheet_name, cell_reference, shape_id, program_id "
            "FROM _internal.embedded_objects"
        ).fetchone() == (
            "ole_object",
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject",
            "xl/embeddings/oleObject1.bin",
            hashlib.sha256(b"%PDF-1.7 test attachment").hexdigest(),
            "Data", "C2", "1025", "Package",
        )
        assert connection.execute(
            "SELECT sheet_id, state FROM _internal.xlsx_sheets WHERE sheet_name='Data'"
        ).fetchone() == ("1", "visible")
        assert connection.execute(
            "SELECT count(*) FROM _internal.attachments"
        ).fetchone()[0] == 1
        placement = connection.execute(
            "SELECT object_kind, shape_id, anchor_type, row_num, column_num "
            "FROM _internal.attachments"
        ).fetchone()
        assert placement == ("package", "1025", "anchor", 2, 3)
        assert connection.execute(
            "SELECT count(*) FROM information_schema.columns "
            "WHERE table_schema = '_internal' AND table_name = 'controls' "
            "AND column_name = 'fields_json'"
        ).fetchone()[0] == 1

        internal_tables = {
            row[0] for row in connection.execute(
                "SELECT table_name FROM information_schema.tables "
                "WHERE table_schema = '_internal'"
            ).fetchall()
        }
        assert {
            "attachments", "controls", "orphan_relationships", "nested_objects",
            "ole_streams", "ole_storages", "ole_decoded_formats",
            "ole_directory_entries", "ole_allocation_anomalies",
        }.issubset(internal_tables)
        chain_columns = {
            row[0] for row in connection.execute(
                "SELECT column_name FROM information_schema.columns "
                "WHERE table_schema = '_internal' AND table_name = 'ole_directory_entries'"
            ).fetchall()
        }
        assert {"sector_chain_json", "sector_chain_file_offsets_json", "sector_chain_status"}.issubset(chain_columns)
        assert "link_errors_json" in chain_columns
        assert "validation_errors_json" in chain_columns
        assert "sector_chain_overlap_errors_json" in chain_columns
    finally:
        connection.close()



def test_xlsx_to_duckdb_preserves_exact_source_workbook_bytes(tmp_path):
    duckdb = pytest.importorskip("duckdb")
    from olecore.duckdb_export import convert_xlsx_to_duckdb

    source = tmp_path / "source-preservation.xlsx"
    destination = tmp_path / "source-preservation.duckdb"
    _workbook_with_ole(source)
    original = source.read_bytes()
    expected_sha256 = hashlib.sha256(original).hexdigest()

    report = convert_xlsx_to_duckdb(source, destination)

    assert report.source_preserved is True
    assert report.source_size_bytes == len(original)
    assert report.source_sha256 == expected_sha256

    connection = duckdb.connect(str(destination), read_only=True)
    try:
        file_name, byte_size, sha256, raw_blob = connection.execute(
            "SELECT file_name, byte_size, sha256, raw_blob "
            "FROM _internal.source_workbook WHERE id = 1"
        ).fetchone()
        assert file_name == source.name
        assert byte_size == len(original)
        assert sha256 == expected_sha256
        assert raw_blob == original
        assert hashlib.sha256(raw_blob).hexdigest() == sha256
    finally:
        connection.close()



def _append_orphan_fat_sector(cfb_bytes):
    import struct
    import olefile

    raw = bytearray(cfb_bytes)
    major = struct.unpack_from("<H", raw, 26)[0]
    sector_size = 512 if major == 3 else 4096
    physical_sector_count = (len(raw) - sector_size) // sector_size
    fat_sector_count = struct.unpack_from("<I", raw, 44)[0]
    header_difat = struct.unpack_from("<109I", raw, 76)
    fat_sector_ids = [
        sector_id for sector_id in header_difat
        if sector_id != 0xFFFFFFFF
    ]

    # Choose a new physical sector whose FAT slot already exists in the
    # current FAT capacity. The sector is deliberately not linked from any
    # Directory entry or system chain.
    orphan_sector_id = physical_sector_count
    fat_sector_index = orphan_sector_id // (sector_size // 4)
    if fat_sector_index >= len(fat_sector_ids):
        pytest.skip("fixture FAT does not have room for an extra orphan sector")
    with olefile.OleFileIO(__import__("io").BytesIO(cfb_bytes)) as compound:
        fat = compound.fat
        if orphan_sector_id >= len(fat):
            pytest.skip("fixture FAT does not cover next physical sector: major={}, sector_size={}, raw_bytes={}, physical_sectors={}, fat_entries={}, header_fat_sectors={}".format(major, sector_size, len(raw), physical_sector_count, len(fat), fat_sector_count))
        prior_fat_value = int(fat[orphan_sector_id]) & 0xFFFFFFFF
        if prior_fat_value != 0xFFFFFFFF:  # FREESECT
            pytest.skip(
                "next physical sector slot is not FREESECT (observed 0x{:08X})".format(
                    prior_fat_value
                )
            )
    raw.extend(bytes(sector_size))
    fat_sector_id = fat_sector_ids[fat_sector_index]
    fat_entry_offset = (
        (fat_sector_id + 1) * sector_size
        + (orphan_sector_id % (sector_size // 4)) * 4
    )
    # The slot was confirmed FREESECT before the append. Mark the newly
    # present physical sector as an allocated, unowned one-sector chain.
    struct.pack_into("<I", raw, fat_entry_offset, 0xFFFFFFFE)
    return bytes(raw), orphan_sector_id


def test_duckdb_export_persists_orphan_fat_allocation_anomaly(tmp_path):
    pytest.importorskip("cfbpy")
    pytest.importorskip("olefile")
    duckdb = pytest.importorskip("duckdb")

    from olecore import CfbpyCompoundFileBuilder, parse_ole
    from olecore.duckdb_export import convert_xlsx_to_duckdb

    clean = CfbpyCompoundFileBuilder().build({
        ("Vendor", "Tiny"): b"tiny stream",
        ("LargeStream",): b"L" * 5000,
    })
    embedded, orphan_sector_id = _append_orphan_fat_sector(clean)
    parsed = parse_ole(embedded)
    assert parsed.metadata["sector_chain_orphan_allocated_fat_sectors"] == [orphan_sector_id]

    source = tmp_path / "orphan-sector.xlsx"
    destination = tmp_path / "orphan-sector.duckdb"
    _workbook_with_ole(source, embedded)
    report = convert_xlsx_to_duckdb(source, destination, inspect_ole=True)

    assert report.sector_chain_orphan_allocated_fat_sector_count == 1
    assert report.sector_chain_orphan_allocated_mini_sector_count == 0
    assert report.allocation_anomaly_count >= 1

    connection = duckdb.connect(str(destination), read_only=True)
    try:
        rows = connection.execute(
            "SELECT anomaly_code, chain_kind, sector_id "
            "FROM _internal.ole_allocation_anomalies"
        ).fetchall()
        assert ("orphan_allocated_fat_sector", None, orphan_sector_id) in rows
    finally:
        connection.close()


def test_xlsx_to_duckdb_persists_physical_cfb_directory_and_sector_chains(tmp_path):
    pytest.importorskip("cfbpy")
    pytest.importorskip("olefile")
    duckdb = pytest.importorskip("duckdb")

    from olecore import CfbpyCompoundFileBuilder, parse_ole
    from olecore.duckdb_export import convert_xlsx_to_duckdb

    embedded = CfbpyCompoundFileBuilder().build({
        ("Vendor", "Tiny"): b"tiny stream",
        ("LargeStream",): b"L" * 5000,
    })
    parsed_cfb = parse_ole(embedded)
    assert parsed_cfb.metadata["directory_link_anomaly_count"] == 0, parsed_cfb.metadata["directory_link_anomalies"]
    assert parsed_cfb.metadata["directory_tree_anomaly_count"] == 0, parsed_cfb.metadata["directory_tree_anomalies"]
    source = tmp_path / "cfb-attachment.xlsx"
    destination = tmp_path / "cfb-attachment.duckdb"
    _workbook_with_ole(source, embedded)
    report = convert_xlsx_to_duckdb(source, destination, inspect_ole=True)

    assert report.attachment_count == 1
    assert report.directory_entry_count >= 4
    assert report.sector_chain_anomaly_count == 0
    assert report.directory_link_anomaly_count == 0
    assert report.directory_tree_anomaly_count == 0
    assert report.directory_record_validation_anomaly_count == 0
    assert report.sector_chain_overlap_anomaly_count == 0
    assert report.sector_chain_overallocated_count == 0
    assert report.sector_chain_overlap_anomaly_count == 0
    assert report.sector_chain_orphan_allocated_fat_sector_count == 0
    assert report.sector_chain_orphan_allocated_mini_sector_count == 0
    assert report.allocation_anomaly_count == 0

    connection = duckdb.connect(str(destination), read_only=True)
    try:
        rows = connection.execute(
            "SELECT name, entry_type_name, directory_path, sector_chain_kind, "
            "sector_chain_status, link_errors_json, validation_errors_json, "
            "sector_chain_overlap_errors_json "
            "FROM _internal.ole_directory_entries "
            "ORDER BY directory_id"
        ).fetchall()
        assert any(row[1] == "root" for row in rows)
        assert any(row[2] == "Vendor/Tiny" and row[4] == "complete" for row in rows)
        assert any(row[3] == "fat" and row[4] == "complete" for row in rows)
        assert all(row[5] == "[]" and row[6] == "[]" and row[7] == "[]" for row in rows)
        assert connection.execute("SELECT count(*) FROM _internal.ole_allocation_anomalies").fetchone()[0] == 0
    finally:
        connection.close()


def test_projection_uses_physical_extent_and_avoids_sheet_name_collision(tmp_path):
    duckdb = pytest.importorskip("duckdb")
    openpyxl = pytest.importorskip("openpyxl")
    from olecore.duckdb_export import convert_xlsx_to_duckdb

    source = tmp_path / "sheet-name.xlsx"
    destination = tmp_path / "sheet-name.duckdb"
    workbook = openpyxl.Workbook()
    first = workbook.active
    first.title = "sheet_0001"
    first.append(["Value"])
    first.append([11])
    second = workbook.create_sheet("Other")
    second.append(["Count"])
    second.append([22])
    workbook.save(source)

    # Simulate a stale/overstated Excel worksheet dimension. Physical cells
    # are still only A1:A2 and A1:A2.
    with zipfile.ZipFile(source, "r") as package:
        entries = {name: package.read(name) for name in package.namelist()}
    sheet_xml = entries["xl/worksheets/sheet1.xml"]
    entries["xl/worksheets/sheet1.xml"] = sheet_xml.replace(
        b'ref="A1:A2"', b'ref="A1:XFD1048576"'
    )
    with zipfile.ZipFile(source, "w", compression=zipfile.ZIP_DEFLATED) as package:
        for name, data in entries.items():
            package.writestr(name, data)

    report = convert_xlsx_to_duckdb(source, destination)

    assert report.conversion_complete is True
    assert report.projection_truncated_sheet_count == 0
    assert report.projection_row_count == 2
    assert report.projection_cell_count == 2

    connection = duckdb.connect(str(destination), read_only=True)
    try:
        assert connection.execute(
            'SELECT "Value" FROM main."sheet_0001" WHERE "_excel_row"=2'
        ).fetchone()[0] == 11
        assert connection.execute(
            'SELECT "Count" FROM main."Other" WHERE "_excel_row"=2'
        ).fetchone()[0] == 22
        assert connection.execute(
            "SELECT count(*) FROM information_schema.tables "
            "WHERE table_schema='_internal' AND table_name='sheet_0001'"
        ).fetchone()[0] == 1
    finally:
        connection.close()


def test_projection_limit_is_explicit_and_raw_cell_catalog_remains_complete(tmp_path):
    duckdb = pytest.importorskip("duckdb")
    openpyxl = pytest.importorskip("openpyxl")
    from olecore.duckdb_export import convert_xlsx_to_duckdb

    source = tmp_path / "bounded.xlsx"
    destination = tmp_path / "bounded.duckdb"
    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.title = "Data"
    sheet["A1"] = "Value"
    sheet["A2"] = "first"
    sheet["A200"] = "last"
    workbook.save(source)

    report = convert_xlsx_to_duckdb(
        source,
        destination,
        header_row=1,
        max_projection_cells=15,
    )

    assert report.projection_row_count == 15
    assert report.projection_cell_count == 15
    assert report.projection_truncated_sheet_count == 1
    assert report.conversion_complete is False
    assert "one_or_more_worksheet_projections_truncated" in report.incomplete_reasons

    connection = duckdb.connect(str(destination), read_only=True)
    try:
        assert connection.execute(
            'SELECT count(*) FROM main."Data"'
        ).fetchone()[0] == 15
        assert connection.execute(
            'SELECT max("_excel_row") FROM main."Data"'
        ).fetchone()[0] == 16
        # The full source and physical XML cell catalog are not truncated.
        assert connection.execute(
            "SELECT count(*) FROM _internal.xlsx_cells "
            "WHERE sheet_name='Data' AND cell_ref='A200'"
        ).fetchone()[0] == 1
        assert connection.execute(
            "SELECT value FROM _internal.conversion_diagnostics "
            "WHERE metric='conversion_complete'"
        ).fetchone()[0] == "false"
    finally:
        connection.close()
