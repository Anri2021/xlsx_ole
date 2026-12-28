# Parser-free XLSX/OPC library

The `xlsxopc` package is a standalone, standard-library-only reader for XLSX and
Open Packaging Conventions (OPC). It has no imports from `olecore`,
`xlsxduckdb`, or a database driver.

## Public API

```python
from xlsxopc import (
    read_xlsx_sheets, read_xlsx_objects, read_xlsx_object_blobs,
    read_xlsx_manifest, read_xlsx_package_parts,
    read_xlsx_relationships, read_xlsx_cells, read_xlsx_structures,
)
```

- `read_xlsx_sheets()` catalogs worksheet and chart-sheet declarations,
  including sheet ID, visibility, relationship ID/type and part path.
- `read_xlsx_objects()` inventories object-bearing OPC relationships, with
  full Relationship Type URI, Content Type, target, object kind, placement
  metadata and optional target-size limit for hashing.
- `read_xlsx_object_blobs()` returns exact original bytes for internal object
  targets only. External targets are never fetched.
- `read_xlsx_manifest()` catalogs worksheet OLE placements, ActiveX controls,
  VML/Form Controls and orphan object relationships. Set `include_blobs=False`
  to keep payloads out of the manifest while retaining metadata and part refs.
- `read_xlsx_package_parts()` inventories every ZIP part, including unknown
  parts, preserving original uncompressed BLOBs or explicit skipped/error state.
- `read_xlsx_relationships()` catalogs all `.rels` files, including external,
  orphan, malformed and duplicate-ID relationships.
- `read_xlsx_cells()` inventories physically stored cell values and formula
  metadata; `read_xlsx_structures()` catalogs generic XML structure.

## Preservation and limitations

The original XLSX file is the byte-for-byte source. Package parts are
individually addressable and unknown parts remain preserved. Object records
reference `target_part`; the part catalog is the binary owner. This is a
relationship/package inventory, not a semantic parser for every Excel
feature, VBA, pivot internals or private vendor payloads.

XLSB and encrypted Office packages are not ordinary XLSX/OPC ZIP workbooks
and are outside the current reader scope. Size and ZIP/XML limits are
configurable; skipped/error states are explicit.

For a database-independent transfer contract and sink protocol see
[DATABASE_CONTRACT.md](DATABASE_CONTRACT.md).


## קריאה מדורגת של תאים

`iter_xlsx_cells(source, sheets=None, ...)` הוא iterator שמנתח את worksheet XML דרך `ZipFile.open()` ו־`ElementTree.iterparse()`. תאי XML ושורות שכבר עובדו מנוקים מהעץ, ולכן אין צורך לטעון את כל XML של כל גיליון לעץ ElementTree או לשמור את כל רשומות התאים בזיכרון. טבלת Shared Strings כפופה ל־`max_shared_strings_size` נפרד: עד 1 MiB היא נשמרת ברשימה בזיכרון, ומעל לכך נבנית בהדרגה בטבלת SQLite זמנית. האינדקס הזמני נסגר ונמחק בסיום, בכשל או בסגירה מוקדמת של ה־iterator.

`read_xlsx_cells()` נשארת פונקציית נוחות תואמת שמחזירה tuple ממוין. לקבצים גדולים יש להעדיף את iterator ולבנות batches ביעד.

## Streaming של מבני XML

`iter_xlsx_structures(source, ...)` מנתחת חלקי XML דרך `ElementTree.iterparse()` ומנקה nodes לאחר השלמתם. היא מחזירה records עם `ordinal` בסדר preorder המקורי, אך ה־iterator עצמו מפיק אותם כשהאלמנט נסגר (postorder) כדי לשמור על text מלא. `read_xlsx_structures()` נשאר wrapper תואם שממיין לפי סדר החבילה וה־ordinal ומחזיר tuple.
