from __future__ import annotations

import hashlib
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

import openpyxl

from xlsxopc import read_xlsx_cells, read_xlsx_package_parts, read_xlsx_structures, read_xlsx_relationships


def _workbook(path: Path):
    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.title = "Data"
    sheet["A1"] = 12
    sheet["B1"] = 30
    sheet["C1"] = "=SUM(A1:B1)"
    sheet["C1"].number_format = "0.00"
    sheet["D1"] = "literal text"
    workbook.save(path)


def test_package_part_catalog_preserves_unknown_parts_and_hashes(tmp_path):
    path = tmp_path / "catalog.xlsx"
    _workbook(path)
    extra = b"vendor-specific opaque workbook part"
    with zipfile.ZipFile(path, "a", compression=zipfile.ZIP_DEFLATED) as archive:
        archive.writestr("custom/vendorPart.bin", extra)

    parts = read_xlsx_package_parts(path)
    by_name = {part.part_name: part for part in parts}
    part = by_name["custom/vendorPart.bin"]

    assert part.raw_blob == extra
    assert part.sha256 == hashlib.sha256(extra).hexdigest()
    assert part.size == len(extra)
    assert part.read_status == "read"
    assert "xl/workbook.xml" in by_name


def test_package_part_size_limit_is_explicit(tmp_path):
    path = tmp_path / "limited.xlsx"
    _workbook(path)

    parts = read_xlsx_package_parts(path, max_part_size=1)
    worksheet = next(part for part in parts if part.part_name.endswith("sheet1.xml"))

    assert worksheet.raw_blob is None
    assert worksheet.read_status == "skipped_size_limit"
    assert worksheet.read_error


def test_physical_cell_catalog_preserves_formula_style_and_values(tmp_path):
    path = tmp_path / "cells.xlsx"
    _workbook(path)

    cells = read_xlsx_cells(path)
    by_ref = {cell.cell_ref: cell for cell in cells}

    assert by_ref["A1"].value_raw == "12"
    assert by_ref["B1"].value_raw == "30"
    assert by_ref["C1"].formula == "SUM(A1:B1)"
    assert by_ref["C1"].has_formula is True
    assert by_ref["D1"].has_formula is False
    assert by_ref["C1"].style_id is not None
    assert by_ref["D1"].value_text == "literal text"
    assert by_ref["C1"].sheet_name == "Data"


def test_sheet_structure_catalog_keeps_merges_hyperlinks_and_row_column_properties(tmp_path):
    path = tmp_path / "structures.xlsx"
    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.title = "Structure"
    sheet["A1"] = "linked"
    sheet["A1"].hyperlink = "https://example.test/resource"
    sheet.merge_cells("B1:C1")
    sheet["B1"] = "merged"
    sheet.row_dimensions[1].height = 27
    sheet.column_dimensions["A"].width = 22
    sheet.freeze_panes = "B2"
    from openpyxl.comments import Comment
    sheet["D1"].comment = Comment("VML comment text", "olecore-test")
    workbook.save(path)

    from xlsxopc import read_xlsx_structures

    records = read_xlsx_structures(path)
    by_name = {}
    for item in records:
        by_name.setdefault(item.element_name, []).append(item)

    assert any(item.attributes.get("ref") == "B1:C1" for item in by_name["mergeCell"])
    hyperlink = next(item for item in by_name["hyperlink"] if item.attributes.get("ref") == "A1")
    assert hyperlink.relationship_target == "https://example.test/resource"
    assert any(item.attributes.get("ht") == "27" for item in by_name["row"])
    assert any(item.attributes.get("width") == "22" for item in by_name["col"])
    assert any(item.element_name == "pane" for item in records)
    assert any(item.source_part.lower().endswith(".vml") and item.element_name == "shape" for item in records)
    cell = next(item for item in read_xlsx_cells(path) if item.cell_ref == "A1")
    assert cell.value_text == "linked"


def test_opc_relationship_catalog_preserves_source_and_external_targets(tmp_path):
    from xlsxopc import read_xlsx_relationships

    path = tmp_path / "relationships.xlsx"
    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet["A1"] = "link"
    sheet["A1"].hyperlink = "https://example.test/target"
    workbook.save(path)

    relationships = read_xlsx_relationships(path)
    assert any(
        item.relationship_part == "_rels/.rels"
        and item.relationship_type.endswith("/officeDocument")
        and item.resolved_target == "xl/workbook.xml"
        for item in relationships
    )
    assert any(
        item.relationship_type.endswith("/hyperlink")
        and item.target == "https://example.test/target"
        and item.is_external is True
        and item.read_status == "read"
        for item in relationships
    )


def test_opc_relationship_catalog_reports_missing_duplicate_and_invalid_targets(tmp_path):
    from xlsxopc import read_xlsx_relationships

    path = tmp_path / "broken-relationships.xlsx"
    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet["A1"] = "link"
    sheet["A1"].hyperlink = "https://example.test/target"
    workbook.save(path)

    relationship_part = "xl/worksheets/_rels/sheet1.xml.rels"
    with zipfile.ZipFile(path, "r") as package:
        entries = {name: package.read(name) for name in package.namelist()}
    rel_root = ET.fromstring(entries[relationship_part])
    ns = "http://schemas.openxmlformats.org/package/2006/relationships"
    ET.SubElement(rel_root, f"{{{ns}}}Relationship", {
        "Id": "rIdMissing",
        "Type": "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image",
        "Target": "../media/not-present.png",
    })
    ET.SubElement(rel_root, f"{{{ns}}}Relationship", {
        "Id": "rIdMode",
        "Type": "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image",
        "Target": "../media/not-present-2.png",
        "TargetMode": "invalid",
    })
    # Reuse the original hyperlink relationship ID to test duplicate IDs.
    original_id = next(node.get("Id") for node in rel_root if node.get("Type", "").endswith("/hyperlink"))
    ET.SubElement(rel_root, f"{{{ns}}}Relationship", {
        "Id": original_id,
        "Type": "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image",
        "Target": "../media/duplicate.png",
    })
    entries[relationship_part] = ET.tostring(rel_root, encoding="utf-8", xml_declaration=True)
    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as package:
        for name, data in entries.items():
            package.writestr(name, data)

    records = read_xlsx_relationships(path)
    sheet_records = [item for item in records if item.relationship_part == relationship_part]
    assert next(item for item in sheet_records if item.relationship_id == "rIdMissing").read_status == "missing_target"
    assert next(item for item in sheet_records if item.relationship_id == "rIdMode").read_status == "invalid_target_mode"
    assert any(item.read_status == "duplicate_relationship_id" for item in sheet_records)


def test_cell_reference_parser_rejects_malformed_or_out_of_grid_coordinates():
    import pytest
    from xlsxopc.package_catalog import XlsxCatalogError, _cell_coordinates

    assert _cell_coordinates("XFD1048576") == (1_048_576, 16_384)
    for reference in ("A0", "A1048577", "XFE1", "A1B2", "A-1", "Å1"):
        with pytest.raises(XlsxCatalogError):
            _cell_coordinates(reference)


def test_structure_catalog_rejects_boolean_resource_limits(tmp_path):
    import pytest
    from xlsxopc import read_xlsx_structures

    path = tmp_path / "structure-limits.xlsx"
    _workbook(path)
    for option in ("max_xml_size", "max_elements", "max_total_elements"):
        with pytest.raises(ValueError, match="positive integer"):
            read_xlsx_structures(path, **{option: True})


def test_cell_catalog_rejects_boolean_xml_limit_even_with_supplied_sheets(tmp_path):
    import pytest

    path = tmp_path / "cell-limits.xlsx"
    _workbook(path)
    with pytest.raises(ValueError, match="max_xml_size must be a positive integer"):
        read_xlsx_cells(path, sheets=(), max_xml_size=True)


def test_iter_xlsx_cells_matches_compatibility_reader_and_yields_incrementally(tmp_path):
    from xlsxopc import iter_xlsx_cells

    path = tmp_path / "streamed-cells.xlsx"
    _workbook(path)

    iterator = iter_xlsx_cells(path)
    assert iter(iterator) is iterator
    first = next(iterator)
    assert first.cell_ref == "A1"
    assert first.value_raw == "12"

    streamed = [first, *iterator]
    collected = read_xlsx_cells(path)
    assert streamed == list(collected)
    assert [item.cell_ref for item in streamed] == ["A1", "B1", "C1", "D1"]


def test_iter_xlsx_cells_handles_multiple_rows_and_inline_strings(tmp_path):
    from xlsxopc import iter_xlsx_cells

    path = tmp_path / "many-rows.xlsx"
    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.title = "Many"
    for row in range(1, 2001):
        sheet.cell(row=row, column=1, value=row)
        sheet.cell(row=row, column=2, value=f"row-{row}")
    workbook.save(path)

    iterator = iter_xlsx_cells(path)
    first = next(iterator)
    assert first.cell_ref == "A1"
    remainder = sum(1 for _ in iterator)
    assert remainder == 3999


def test_iter_xlsx_structures_matches_sorted_compatibility_reader(tmp_path):
    from xlsxopc import iter_xlsx_structures

    path = tmp_path / "streamed-structures.xlsx"
    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.title = "Structure"
    sheet["A1"] = "linked"
    sheet["A1"].hyperlink = "https://example.test/resource"
    sheet.merge_cells("B1:C1")
    sheet["B1"] = "merged"
    from openpyxl.comments import Comment
    sheet["D1"].comment = Comment("comment content", "test")
    workbook.save(path)

    iterator = iter_xlsx_structures(path)
    assert iter(iterator) is iterator
    first = next(iterator)
    assert first.source_part
    streamed = [first, *iterator]
    compatibility = list(read_xlsx_structures(path))

    key = lambda item: (item.source_part, item.ordinal)
    assert sorted(streamed, key=key) == sorted(compatibility, key=key)
    names = {item.element_name for item in streamed}
    assert "mergeCell" in names
    assert "hyperlink" in names


def test_iter_xlsx_structures_reports_limits_without_losing_markers(tmp_path):
    from xlsxopc import iter_xlsx_structures

    path = tmp_path / "streamed-structure-limits.xlsx"
    _workbook(path)

    records = list(iter_xlsx_structures(path, max_elements=1))
    assert any(item.element_name == "xml_structure_catalog_truncated" for item in records)


def test_object_inventory_hashes_large_opaque_target_without_returning_payload(tmp_path):
    from xlsxopc import read_xlsx_objects

    path = tmp_path / "large-opaque-object.xlsx"
    _workbook(path)
    payload = bytes(range(256)) * 32_768  # 8 MiB, deterministic and non-text payload.
    relationship_ns = "http://schemas.openxmlformats.org/package/2006/relationships"
    office_rel_ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ET.register_namespace("", relationship_ns)
    rel_root = ET.Element(f"{{{relationship_ns}}}Relationships")
    ET.SubElement(rel_root, f"{{{relationship_ns}}}Relationship", {
        "Id": "rLargeOpaque",
        "Type": f"{office_rel_ns}/oleObject",
        "Target": "../embeddings/large.bin",
    })
    with zipfile.ZipFile(path, "a", compression=zipfile.ZIP_DEFLATED) as archive:
        archive.writestr(
            "xl/worksheets/_rels/sheet1.xml.rels",
            ET.tostring(rel_root, encoding="utf-8", xml_declaration=True),
        )
        archive.writestr("xl/embeddings/large.bin", payload)

    record = next(
        item for item in read_xlsx_objects(path)
        if item.relationship_id == "rLargeOpaque"
    )
    assert record.target_part == "xl/embeddings/large.bin"
    assert record.size_bytes == len(payload)
    assert record.sha256 == hashlib.sha256(payload).hexdigest()
    assert not hasattr(record, "raw_blob")


def test_iter_xlsx_structures_preserves_parent_attributes_while_clearing_children(tmp_path):
    from xlsxopc import iter_xlsx_structures

    path = tmp_path / "structure-parent-metadata.xlsx"
    _workbook(path)
    with zipfile.ZipFile(path, "r") as archive:
        entries = {name: archive.read(name) for name in archive.namelist()}

    root = ET.fromstring(entries["xl/worksheets/sheet1.xml"])
    sheet_data = next(
        node for node in root
        if node.tag.rsplit("}", 1)[-1] == "sheetData"
    )
    sheet_data.set("catalogMarker", "keep-me")
    entries["xl/worksheets/sheet1.xml"] = ET.tostring(
        root, encoding="utf-8", xml_declaration=True
    )
    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as archive:
        for name, value in entries.items():
            archive.writestr(name, value)

    records = list(iter_xlsx_structures(path))
    record = next(item for item in records if item.element_name == "sheetData")
    assert record.attributes["catalogMarker"] == "keep-me"
