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
