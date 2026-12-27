from __future__ import annotations

import csv
import hashlib
import shutil
import subprocess
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

import openpyxl
import pytest

from applications.xlsx_to_duckdb.pipeline import run_conversion


def _xlsx_with_two_ole_objects(path: Path):
    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.title = "Data"
    sheet["A1"] = 10
    sheet["B1"] = 20
    # An OLE anchor can coexist with a meaningful typed cell value.
    sheet["C2"] = 123
    sheet["D2"] = "=A1+B1"
    sheet["D2"].number_format = "0.00"
    sheet["A1"].hyperlink = "https://example.test/original"
    sheet.merge_cells("E1:F1")
    sheet["E1"] = "merged"
    sheet.row_dimensions[1].height = 25
    sheet.column_dimensions["A"].width = 21
    sheet.freeze_panes = "B2"
    workbook.save(path)

    main_ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    rel_ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    x14_ns = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
    xdr_ns = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
    relationship_ns = "http://schemas.openxmlformats.org/package/2006/relationships"
    ET.register_namespace("", main_ns)
    ET.register_namespace("r", rel_ns)
    ET.register_namespace("x14", x14_ns)
    ET.register_namespace("xdr", xdr_ns)

    with zipfile.ZipFile(path, "r") as source:
        entries = {name: source.read(name) for name in source.namelist()}

    sheet_root = ET.fromstring(entries["xl/worksheets/sheet1.xml"])
    ole_objects = ET.SubElement(sheet_root, f"{{{main_ns}}}oleObjects")
    for index in (1, 2):
        ole = ET.SubElement(ole_objects, f"{{{main_ns}}}oleObject", {
            "progId": "Package",
            "shapeId": str(1024 + index),
            f"{{{rel_ns}}}id": f"rIdOle{index}",
        })
        object_properties = ET.SubElement(ole, f"{{{x14_ns}}}objectPr", {
            f"{{{rel_ns}}}id": "rIdIcon",
        })
        anchor = ET.SubElement(object_properties, f"{{{xdr_ns}}}anchor")
        start = ET.SubElement(anchor, f"{{{xdr_ns}}}from")
        ET.SubElement(start, f"{{{xdr_ns}}}col").text = "2"
        ET.SubElement(start, f"{{{xdr_ns}}}colOff").text = str(index * 10)
        ET.SubElement(start, f"{{{xdr_ns}}}row").text = "1"
        ET.SubElement(start, f"{{{xdr_ns}}}rowOff").text = str(index * 20)
    entries["xl/worksheets/sheet1.xml"] = ET.tostring(
        sheet_root, encoding="utf-8", xml_declaration=True
    )

    sheet_rels = (
        ET.fromstring(entries["xl/worksheets/_rels/sheet1.xml.rels"])
        if "xl/worksheets/_rels/sheet1.xml.rels" in entries
        else ET.Element(f"{{{relationship_ns}}}Relationships")
    )
    for index in (1, 2):
        ET.SubElement(sheet_rels, f"{{{relationship_ns}}}Relationship", {
            "Id": f"rIdOle{index}",
            "Type": f"{rel_ns}/oleObject",
            "Target": f"../embeddings/oleObject{index}.bin",
        })
    ET.SubElement(sheet_rels, f"{{{relationship_ns}}}Relationship", {
        "Id": "rIdIcon",
        "Type": f"{rel_ns}/image",
        "Target": "../media/icon.png",
    })
    entries["xl/worksheets/_rels/sheet1.xml.rels"] = ET.tostring(
        sheet_rels, encoding="utf-8", xml_declaration=True
    )
    payloads = {
        "xl/embeddings/oleObject1.bin": b"%PDF-1.7 first embedded payload",
        "xl/embeddings/oleObject2.bin": b"%PDF-1.7 second embedded payload",
    }
    entries.update(payloads)
    entries["xl/media/icon.png"] = b"not-a-real-image-but-preserved-in-source"

    # A non-standard, opaque part proves that the package catalog does not
    # limit itself to the pieces understood by the OLE parser.
    entries["custom/vendor.bin"] = b"opaque vendor extension"
    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as target:
        for name, data in entries.items():
            target.writestr(name, data)
    return payloads


def test_unified_application_extracts_links_csv_and_duckdb(tmp_path):
    pytest.importorskip("duckdb")

    source = tmp_path / "source.xlsx"
    output = tmp_path / "output"
    payloads = _xlsx_with_two_ole_objects(source)
    original = source.read_bytes()
    original_sha = hashlib.sha256(original).hexdigest()

    report = run_conversion(source, output, header_row=1)

    assert report.attachment_count == 2
    assert report.exported_payload_count == 2
    assert report.cell_link_count == 2
    assert report.conversion_complete is True
    assert report.verification_error_count == 0
    assert report.verification_errors == ()
    assert report.source_sha256 == original_sha

    # Original source stays untouched.
    assert source.read_bytes() == original

    # Payload files and CSV hashes match the selected embedded payload bytes.
    with report_path(report.ole_map_csv).open("r", encoding="utf-8-sig", newline="") as handle:
        rows = list(csv.DictReader(handle))
    assert len(rows) == 2
    for row, expected in zip(rows, payloads.values()):
        exported = output / row["rel_path"]
        assert exported.read_bytes() == expected
        assert row["data_sha256"] == hashlib.sha256(expected).hexdigest()

    # The fixed workbook removes OLE nodes and makes one link for the shared cell.
    fixed = openpyxl.load_workbook(report.fixed_xlsx, data_only=False)
    try:
        sheet = fixed["Data"]
        assert sheet["C2"].value == 123
        assert sheet["C2"].hyperlink is not None
        assert "OLE_0001" in sheet["C2"].hyperlink.tooltip
        assert "OLE_0002" in sheet["C2"].hyperlink.tooltip
        assert sheet["C2"].hyperlink.display == "OLE_0001 (+1)"
        assert sheet["C2"].hyperlink.target.startswith("../../attachments/")
        assert "/c03" in sheet["C2"].hyperlink.target
        assert not sheet["C2"].hyperlink.target.lower().endswith(".pdf")
        assert sheet["D2"].value == "=A1+B1"
        assert sheet["A1"].hyperlink.target == "https://example.test/original"
    finally:
        fixed.close()

    # The exact original package and the parsed catalogue are both in DuckDB.
    import duckdb

    connection = duckdb.connect(report.duckdb_file, read_only=True)
    try:
        raw = connection.execute(
            "SELECT raw_blob, sha256 FROM _internal.source_workbook WHERE id=1"
        ).fetchone()
        assert raw[0] == original
        assert hashlib.sha256(raw[0]).hexdigest() == raw[1] == original_sha

        custom_part = connection.execute(
            "SELECT raw_blob FROM _internal.xlsx_package_parts "
            "WHERE part_name='custom/vendor.bin'"
        ).fetchone()[0]
        assert custom_part == b"opaque vendor extension"

        formula = connection.execute(
            "SELECT formula FROM _internal.xlsx_cells "
            "WHERE sheet_name='Data' AND cell_ref='D2'"
        ).fetchone()[0]
        assert formula == "A1+B1"

        external_link = connection.execute(
            "SELECT target, is_external, read_status FROM _internal.xlsx_relationships "
            "WHERE relationship_type LIKE '%/hyperlink' AND target='https://example.test/original'"
        ).fetchone()
        assert external_link == ("https://example.test/original", True, "read")
        assert connection.execute(
            "SELECT count(*) FROM _internal.xlsx_relationships"
        ).fetchone()[0] > 0

        structures = connection.execute(
            "SELECT element_name, attributes_json, relationship_target "
            "FROM _internal.xlsx_structures"
        ).fetchall()
        assert any(name == "mergeCell" and '"ref": "E1:F1"' in attrs for name, attrs, _ in structures)
        assert any(name == "col" and '"width": "21"' in attrs for name, attrs, _ in structures)
        assert any(target == "https://example.test/original" for _, _, target in structures)
        assert connection.execute(
            "SELECT value FROM _internal.conversion_diagnostics "
            "WHERE metric='structure_record_count'"
        ).fetchone()[0].isdigit()

        links = connection.execute(
            "SELECT count(*) FROM _internal.cell_links WHERE sheet_name='Data' AND row_num=2 AND column_num=3"
        ).fetchone()[0]
        assert links == 2

        file_blobs = connection.execute(
            "SELECT p.raw_blob FROM _internal.ole_map m "
            "JOIN _internal.xlsx_package_parts p ON p.part_name = m.target_part "
            "ORDER BY m.id"
        ).fetchall()
        assert [row[0] for row in file_blobs] == list(payloads.values())
        map_columns = {
            row[0] for row in connection.execute(
                "SELECT column_name FROM information_schema.columns "
                "WHERE table_schema='_internal' AND table_name='ole_map'"
            ).fetchall()
        }
        assert "target_part" in map_columns
        assert "data_blob" not in map_columns and "raw_blob" not in map_columns
        assert not {"parser_status", "format_id", "magic_ext"}.intersection(map_columns)
    finally:
        connection.close()


def report_path(value):
    return Path(value)


def test_inline_tokens_preserve_typed_cell_values_and_extensions():
    from applications.xlsx_to_duckdb.pipeline import _add_inline_tokens

    main_ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"

    numeric = ET.Element(f"{{{main_ns}}}c", {"r": "A1"})
    ET.SubElement(numeric, f"{{{main_ns}}}v").text = "123"
    ET.SubElement(numeric, f"{{{main_ns}}}extLst")
    original_numeric = ET.tostring(numeric)
    _add_inline_tokens(numeric, ["OLE_0001"], [])
    assert ET.tostring(numeric) == original_numeric

    boolean = ET.Element(f"{{{main_ns}}}c", {"r": "B1", "t": "b"})
    ET.SubElement(boolean, f"{{{main_ns}}}v").text = "1"
    original_boolean = ET.tostring(boolean)
    _add_inline_tokens(boolean, ["OLE_0002"], [])
    assert ET.tostring(boolean) == original_boolean

    text = ET.Element(f"{{{main_ns}}}c", {"r": "C1", "t": "inlineStr"})
    inline = ET.SubElement(text, f"{{{main_ns}}}is")
    ET.SubElement(inline, f"{{{main_ns}}}t").text = "keep me"
    ET.SubElement(text, f"{{{main_ns}}}extLst")
    _add_inline_tokens(text, ["OLE_0003"], [])
    assert text.get("t") == "inlineStr"
    assert [item.text for item in text.iter() if item.tag.endswith("}t")] == [
        "keep me\nOLE_0003"
    ]
    assert any(item.tag.endswith("}extLst") for item in text)


def test_application_uses_one_immutable_source_snapshot(tmp_path, monkeypatch):
    pytest.importorskip("duckdb")
    import applications.xlsx_to_duckdb.pipeline as pipeline_module

    source = tmp_path / "snapshot.xlsx"
    output = tmp_path / "snapshot-output"
    _xlsx_with_two_ole_objects(source)
    original = source.read_bytes()
    original_sha = hashlib.sha256(original).hexdigest()
    real_read_manifest = pipeline_module.read_xlsx_manifest
    mutated = False

    def mutate_source_after_manifest(snapshot, *args, **kwargs):
        nonlocal mutated
        result = real_read_manifest(snapshot, *args, **kwargs)
        if not mutated:
            source.write_bytes(b"external concurrent modification")
            mutated = True
        return result

    monkeypatch.setattr(
        pipeline_module, "read_xlsx_manifest", mutate_source_after_manifest
    )
    report = run_conversion(source, output)

    assert mutated is True
    assert report.source_sha256 == original_sha
    import duckdb

    connection = duckdb.connect(report.duckdb_file, read_only=True)
    try:
        source_blob = connection.execute(
            "SELECT raw_blob FROM _internal.source_workbook WHERE id=1"
        ).fetchone()[0]
        assert source_blob == original
        assert hashlib.sha256(source_blob).hexdigest() == original_sha
    finally:
        connection.close()


def test_attachment_output_paths_cannot_escape_through_symlinks(tmp_path):
    from applications.xlsx_to_duckdb.pipeline import _resolve_output_path

    output = tmp_path / "output"
    outside = tmp_path / "outside"
    (output / "attachments").mkdir(parents=True)
    outside.mkdir()
    try:
        (output / "attachments" / "s01").symlink_to(outside, target_is_directory=True)
    except OSError:
        pytest.skip("symlink creation is not available on this platform")

    with pytest.raises(ValueError, match="escapes output directory"):
        _resolve_output_path(
            output, "attachments/s01/r0001/c01/0001.bin"
        )


def test_application_rejects_boolean_resource_limits_before_creating_output(tmp_path):
    source = tmp_path / "input.xlsx"
    output = tmp_path / "not-created"
    _xlsx_with_two_ole_objects(source)

    with pytest.raises(ValueError, match="max_projection_cells"):
        run_conversion(source, output, max_projection_cells=True)

    assert not output.exists()


def test_fixed_workbook_opens_and_roundtrips_in_libreoffice(tmp_path):
    if shutil.which("libreoffice") is None:
        pytest.skip("LibreOffice is not installed")

    source = tmp_path / "libreoffice-source.xlsx"
    output = tmp_path / "conversion-output"
    _xlsx_with_two_ole_objects(source)
    report = run_conversion(source, output, header_row=1)
    assert report.conversion_complete is True

    converted_dir = tmp_path / "libreoffice-resaved"
    converted_dir.mkdir()
    profile_dir = tmp_path / "libreoffice-profile"
    command = [
        "libreoffice",
        "--headless",
        f"-env:UserInstallation={profile_dir.as_uri()}",
        "--convert-to",
        "xlsx",
        "--outdir",
        str(converted_dir),
        report.fixed_xlsx,
    ]
    completed = subprocess.run(
        command,
        capture_output=True,
        text=True,
        timeout=180,
        check=False,
    )
    converted = converted_dir / Path(report.fixed_xlsx).name
    assert completed.returncode == 0, (
        f"LibreOffice failed to open/resave fixed workbook: "
        f"stdout={completed.stdout!r}, stderr={completed.stderr!r}"
    )
    assert converted.is_file(), (
        f"LibreOffice did not produce the resaved workbook: "
        f"stdout={completed.stdout!r}, stderr={completed.stderr!r}"
    )

    with zipfile.ZipFile(converted, "r") as package:
        assert package.testzip() is None
        sheet_xml = ET.fromstring(package.read("xl/worksheets/sheet1.xml"))
        assert not any(
            node.tag.rsplit("}", 1)[-1] == "oleObject"
            for node in sheet_xml.iter()
        )

    workbook = openpyxl.load_workbook(converted, data_only=False)
    try:
        sheet = workbook["Data"]
        assert sheet["C2"].value == 123
        assert sheet["D2"].value == "=A1+B1"
        assert sheet["C2"].hyperlink is not None
        assert "attachments" in sheet["C2"].hyperlink.target
        assert sheet["A1"].hyperlink.target == "https://example.test/original"
        assert "E1:F1" in {str(item) for item in sheet.merged_cells.ranges}
    finally:
        workbook.close()


def test_application_keeps_single_blob_owner_when_package_part_limit_skips_blob(tmp_path):
    pytest.importorskip("duckdb")
    source = tmp_path / "limited-parts.xlsx"
    output = tmp_path / "limited-parts-output"
    payloads = _xlsx_with_two_ole_objects(source)

    report = run_conversion(source, output, max_part_size=8)

    assert report.exported_payload_count == 2
    assert report.conversion_complete is False
    assert report.verification_errors == ()
    import duckdb
    connection = duckdb.connect(report.duckdb_file, read_only=True)
    try:
        rows = connection.execute(
            "SELECT m.target_part, p.read_status, p.raw_blob "
            "FROM _internal.ole_map m JOIN _internal.xlsx_package_parts p "
            "ON p.part_name=m.target_part ORDER BY m.id"
        ).fetchall()
        assert [row[0] for row in rows] == [
            "xl/embeddings/oleObject1.bin", "xl/embeddings/oleObject2.bin"
        ]
        assert all(status == "skipped_size_limit" and blob is None for _, status, blob in rows)
        columns = {
            row[0] for row in connection.execute(
                "SELECT column_name FROM information_schema.columns "
                "WHERE table_schema='_internal' AND table_name='ole_map'"
            ).fetchall()
        }
        assert not {"data_blob", "raw_blob", "payload_blob"}.intersection(columns)
    finally:
        connection.close()
