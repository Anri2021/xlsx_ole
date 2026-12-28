# Excel value semantics

The xlsxopc physical cell catalog preserves the original SpreadsheetML representation. It intentionally does not guess that a numeric value is a date merely because the number looks like a date serial.

The optional ExcelSemanticsContext adds a separate interpretation layer:

- Reads the workbook's 1900/1904 date system.
- Resolves the workbook's styles relationship and maps cell style indexes to number formats.
- Classifies built-in and common custom date/time/duration number formats.
- Interprets strings, booleans, Excel error values, ISO date cells and numeric cells.
- Preserves formulas and cached values separately; formulas are never evaluated.
- Returns the original raw value, formula attributes, style index and number format alongside the interpreted value.

Example:

~~~python
from xlsxopc import (
    ExcelSemanticsContext,
    iter_xlsx_cells,
    interpret_excel_cell,
    read_xlsx_manifest,
)

context = ExcelSemanticsContext.from_xlsx("book.xlsx")
manifest = read_xlsx_manifest("book.xlsx", include_blobs=False)

for cell in iter_xlsx_cells("book.xlsx", manifest.sheets):
    typed = interpret_excel_cell(cell, context)
    print(cell.cell_ref, cell.value_raw, typed.logical_type, typed.value)
~~~

Numeric values without a recognized date/time style remain Decimal values. Date serials use the workbook's date system. In the 1900 system, serial 60 is represented explicitly as the string 1900-02-29 with diagnostic excel_1900_leap_day_is_not_a_gregorian_date, because Excel preserves a fictitious leap day for compatibility. Serial 61 correctly maps to 1900-03-01.

This layer is intentionally advisory. It does not mutate XlsxCellRecord, rewrite the package, infer locale-specific text dates, calculate formulas, or replace the original XLSX bytes. Ambiguous custom formats such as mm remain numeric instead of being guessed as months or minutes.
