from __future__ import annotations

from datetime import date, datetime, time, timedelta
from decimal import Decimal
from pathlib import Path
import zipfile

from xlsxopc import (
    ExcelSemanticsContext,
    XlsxCellRecord,
    classify_excel_number_format,
    interpret_excel_cell,
)


REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"


def _styled_workbook(path: Path, *, date1904: bool = False) -> None:
    date_flag = "1" if date1904 else "0"
    entries = {
        "[Content_Types].xml": b"""<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
          <Default Extension="xml" ContentType="application/xml"/>
          <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
          <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
        </Types>""",
        "xl/workbook.xml": (
            f'<workbook xmlns="{MAIN_NS}"><workbookPr date1904="{date_flag}"/>'
            '<sheets/></workbook>'
        ).encode(),
        "xl/_rels/workbook.xml.rels": f"""<Relationships xmlns="{REL_NS}">
          <Relationship Id="rStyles" Type="{R_NS}/styles" Target="styles.xml"/>
        </Relationships>""".encode(),
        "xl/styles.xml": b"""<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
          <numFmts count="4">
            <numFmt numFmtId="164" formatCode="yyyy-mm-dd"/>
            <numFmt numFmtId="165" formatCode="hh:mm"/>
            <numFmt numFmtId="166" formatCode="[h]:mm:ss"/>
            <numFmt numFmtId="167" formatCode="yyyy-mm-dd hh:mm"/>
          </numFmts>
          <cellXfs count="5">
            <xf numFmtId="0"/>
            <xf numFmtId="164"/>
            <xf numFmtId="165"/>
            <xf numFmtId="166"/>
            <xf numFmtId="167"/>
          </cellXfs>
        </styleSheet>""",
    }
    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as archive:
        for name, payload in entries.items():
            archive.writestr(name, payload)


def _cell(
    *,
    cell_type=None,
    raw=None,
    text=None,
    style_id=None,
    formula=None,
    attributes=None,
):
    return XlsxCellRecord(
        sheet_index=0,
        sheet_name="Data",
        sheet_part="xl/worksheets/sheet1.xml",
        cell_ref="A1",
        row=1,
        column=1,
        cell_type=cell_type,
        style_id=style_id,
        formula=formula,
        formula_attributes=attributes or {},
        has_formula=formula is not None,
        value_raw=raw,
        value_text=text,
        shared_string_index=None,
        has_inline_string=cell_type == "inlineStr",
    )


def test_format_classifier_is_conservative_for_ambiguous_custom_formats():
    assert classify_excel_number_format("yyyy-mm-dd") == "date"
    assert classify_excel_number_format("hh:mm AM/PM") == "time"
    assert classify_excel_number_format("yyyy-mm-dd hh:mm") == "datetime"
    assert classify_excel_number_format("[h]:mm:ss") == "duration"
    assert classify_excel_number_format("mm") == "number"
    assert classify_excel_number_format(None, 14) == "date"
    assert classify_excel_number_format(None, 46) == "duration"


def test_1900_date_system_handles_leap_year_compatibility_and_cached_formula(tmp_path):
    path = tmp_path / "styles-1900.xlsx"
    _styled_workbook(path, date1904=False)
    context = ExcelSemanticsContext.from_xlsx(path)
    assert context.date_system == "1900"
    assert context.number_formats_by_style[1].format_id == 164
    assert [item.kind for item in context.number_formats_by_style] == [
        "number", "date", "time", "duration", "datetime"
    ]

    first = interpret_excel_cell(_cell(raw="1", style_id=1), context)
    fake_leap_day = interpret_excel_cell(_cell(raw="60", style_id=1), context)
    next_day = interpret_excel_cell(_cell(raw="61", style_id=1), context)
    assert first.value == date(1900, 1, 1)
    assert first.logical_type == "date32"
    assert fake_leap_day.value == "1900-02-29"
    assert fake_leap_day.diagnostic == "excel_1900_leap_day_is_not_a_gregorian_date"
    assert next_day.value == date(1900, 3, 1)

    formula = interpret_excel_cell(
        _cell(raw="61.5", style_id=4, formula="SUM(A1:A3)", attributes={"t": "normal"}),
        context,
    )
    assert formula.logical_type == "timestamp"
    assert formula.value == datetime(1900, 3, 1, 12, 0)
    assert formula.formula == "SUM(A1:A3)"
    assert formula.formula_attributes == {"t": "normal"}
    assert formula.raw_value == "61.5"


def test_1904_date_system_and_time_duration_values(tmp_path):
    path = tmp_path / "styles-1904.xlsx"
    _styled_workbook(path, date1904=True)
    context = ExcelSemanticsContext.from_xlsx(path)
    assert context.date_system == "1904"
    assert interpret_excel_cell(_cell(raw="0", style_id=1), context).value == date(1904, 1, 1)
    assert interpret_excel_cell(_cell(raw="0.5", style_id=2), context).value == time(12, 0)
    assert interpret_excel_cell(_cell(raw="1.5", style_id=3), context).value == timedelta(hours=36)


def test_strings_booleans_errors_iso_dates_and_empty_cells():
    context = ExcelSemanticsContext("1900", ())
    assert interpret_excel_cell(_cell(cell_type="s", raw="2", text="Hello"), context).value == "Hello"
    assert interpret_excel_cell(_cell(cell_type="inlineStr", text="Rich text"), context).logical_type == "utf8"
    assert interpret_excel_cell(_cell(cell_type="b", raw="1"), context).value is True
    assert interpret_excel_cell(_cell(cell_type="b", raw="0"), context).value is False
    assert interpret_excel_cell(_cell(cell_type="e", raw="#DIV/0!"), context).logical_type == "error"
    iso = interpret_excel_cell(_cell(cell_type="d", raw="2024-05-06T12:30:00"), context)
    assert iso.value == datetime(2024, 5, 6, 12, 30)
    iso_date = interpret_excel_cell(_cell(cell_type="d", raw="2024-05-06"), context)
    assert iso_date.value == date(2024, 5, 6)
    assert iso_date.logical_type == "date32"
    assert interpret_excel_cell(_cell(), context).logical_type == "null"
    assert interpret_excel_cell(_cell(raw="123.4500"), context).value == Decimal("123.4500")


def test_invalid_numeric_and_style_ids_are_preserved_as_diagnostics():
    context = ExcelSemanticsContext("1900", ())
    invalid = interpret_excel_cell(_cell(raw="not-a-number"), context)
    assert invalid.logical_type == "number"
    assert invalid.value is None
    assert invalid.raw_value == "not-a-number"
    assert invalid.diagnostic == "invalid_numeric_cell_value"

    valid = interpret_excel_cell(_cell(raw="12", style_id=99), context)
    assert valid.value == Decimal("12")
    assert valid.number_format is None
