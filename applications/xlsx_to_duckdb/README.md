# XLSX to DuckDB application

This application uses the standalone `xlsxopc` reader and `xlsxduckdb`
adapter. It catalogs OPC relationships and standard object types, preserves
the original embedded-part bytes, and does not open or decode OLE, CFB,
ActiveX, or vendor payload formats.

## Outputs

Given an input workbook, the application creates:

- `<workbook>_fixed.xlsx` — a convenience copy with supported embedded OLE
  presentation nodes removed and cell links added. The source workbook is
  never modified.
- `ole_map.csv` — one row per embedded or linked object, including its OPC
  relationship, location metadata, original byte size and SHA-256.
- `attachments/` — exact bytes of each internal embedded target part,
  organized by worksheet, row and column. No stream is selected from inside
  an object, and no extracted payload replaces the original target.
- `<workbook>.duckdb` — the original XLSX BLOB, ZIP-part BLOBs, OPC
  relationships, sheet catalog, embedded-object catalog, physical cells,
  XML structures, application links and analytical worksheet projections.

The canonical source is `_internal.source_workbook.raw_blob`. Each embedded
object is linked to its original package part through
`_internal.embedded_objects.target_part`; the bytes are stored once in
`_internal.xlsx_package_parts.raw_blob`. Unknown object types are retained
with `object_kind='unknown'`. External relationships are recorded as
references and are never fetched.

Classification uses the full OPC Relationship Type, package Content Type
and package location. ProgID is retained only as descriptive metadata.

## Install and run

```bash
python -m pip install -e ".[duckdb]"
xlsx-to-duckdb input.xlsx output_directory
```

Direct invocation is also supported:

```bash
python applications/xlsx_to_duckdb/convert.py input.xlsx output_directory
```

For large or unusually complex workbooks, ZIP/XML/structure limits can be
raised explicitly:

```bash
python applications/xlsx_to_duckdb/convert.py input.xlsx output_directory \
  --max-entries 200000 --max-total-uncompressed 1073741824 \
  --max-xml-size 67108864 --max-structure-elements 4000000 \
  --max-projection-cells 10000000
```

For worksheets without a header row:

```bash
python applications/xlsx_to_duckdb/convert.py input.xlsx output_directory --no-header
```

## DuckDB tables

The important source/catalog tables are:

- `_internal.source_workbook` — complete original XLSX bytes and source hash.
- `_internal.xlsx_package_parts` — each ZIP part, metadata, and original
  uncompressed BLOB when materialized.
- `_internal.xlsx_relationships` — full OPC relationship URIs, targets,
  external flags and validation status.
- `_internal.xlsx_sheets` — sheet ID, visibility, relationship ID/type and
  original part path, including chart sheets.
- `_internal.embedded_objects` — one row per object-bearing relationship,
  with relationship/content metadata, placement/shape information and a
  `target_part` reference to the original package-part BLOB.
- `_internal.xlsx_cells` and `_internal.xlsx_structures` — physical cells,
  formulas and XML-structure inventories.
- `_internal.controls` and `_internal.orphan_relationships` — ActiveX/Form
  Control metadata and relationships that could not be matched to a known
  worksheet object/control.
- `_internal.conversion_diagnostics` — materialization and projection limits.

The application adds `_internal.ole_map`, `_internal.cell_links` and
`_internal.v_cell_attachments` for its export map and cell-link workflow.
There is no `_internal.attachments` table, parser-result payload column, or
CFB/decoder inspection table in the normal conversion database.

The analytical worksheet projection is bounded by
`--max-projection-cells` (default five million cells across the workbook).
This projection supports convenient SQL queries; it is not a 1:1
representation of Excel's full presentation model. The original workbook
and package-part catalog remain separate from that projection.

## Parser boundary

The application uses only `xlsxopc` and `xlsxduckdb`. It never calls
`parse_ole()`, opens CFB streams, reads `CONTENTS` streams, chooses an
Ole10Native payload, or runs format-specific parsers.

If a user needs to inspect an embedded file, its original bytes can be read
from `_internal.xlsx_package_parts` using `target_part`, or from the
`attachments/` directory, and passed to a separate tool. `olecore` is an
independent library for generic CFB and published OLE structures; it does
not implement MSG, MSI, BIFF/XLS, VBA, or vendor-private format decoders.

The application never executes embedded files, macros, COM objects or
external links.
