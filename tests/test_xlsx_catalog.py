from __future__ import annotations

import hashlib
import zipfile
from pathlib import Path

import openpyxl

from olecore import read_xlsx_cells, read_xlsx_package_parts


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
    workbook.save(path)

    from olecore import read_xlsx_structures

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


def test_opc_relationship_catalog_preserves_source_and_external_targets(tmp_path):
    from olecore import read_xlsx_relationships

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
