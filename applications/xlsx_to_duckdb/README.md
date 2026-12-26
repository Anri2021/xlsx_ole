# XLSX to DuckDB application

This is the standalone application layer for the reusable `olecore` library.
It replaces the former two-script workflow with one command while keeping
application orchestration out of the library package.

## Outputs

Given an input workbook, the application creates the following in the output
directory:

- `<workbook>_fixed.xlsx` — copy of the XLSX package with embedded OLE
  presentation nodes removed and worksheet cells replaced by `OLE_XXXX`
  identifiers and relative hyperlinks to exported files. The original XLSX is
  never modified. Formula cells keep their formula and receive a hyperlink;
  their attachment identifiers remain in the CSV and DuckDB mapping.
- `ole_map.csv` — one row per embedded or linked OLE object, including
  worksheet/cell placement, relationship metadata, extraction method, payload
  size and SHA-256, source-part name, parser status and any read error.
- `attachments/` — extracted payloads organized by worksheet, row and column.
  When no cell position exists, the object is placed under `unplaced/`.
- `<workbook>.duckdb` — analytical worksheet projections plus the complete
  original XLSX BLOB, XLSX ZIP-part catalog, physical cell/formula catalog,
  OLE/CFB catalogs, original embedded-object BLOBs, exported payload BLOBs,
  CSV-equivalent mapping and cell-to-attachment links.

The linked workbook is a convenience artifact, not the canonical source.
The exact input XLSX bytes are retained in
`_internal.source_workbook.raw_blob`; all non-modified OPC parts are copied
with their uncompressed contents unchanged. Worksheet parts that must be
edited are XML-serialized, and may therefore differ in whitespace or namespace
prefix formatting. The original workbook remains byte-for-byte recoverable
from DuckDB.

## Install and run

From a source checkout:

```bash
python -m pip install -e ".[duckdb]"
xlsx-to-duckdb input.xlsx output_directory
```

The application is also packaged as an installable command entry point while
remaining physically separate from the reusable `src/olecore` library.
For a source checkout, direct invocation remains available:

```bash
python applications/xlsx_to_duckdb/convert.py input.xlsx output_directory
```

Optional settings:

```bash
python applications/xlsx_to_duckdb/convert.py input.xlsx output_directory \
  --header-row 1 --ansi-encoding cp1255
```

For large or unusually complex workbooks, ZIP/XML/structure limits can be raised explicitly:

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

The library creates `_internal.source_workbook`,
`_internal.xlsx_package_parts`, `_internal.xlsx_cells`,
`_internal.attachments`, `_internal.ole_streams`,
`_internal.ole_storages`, `_internal.ole_directory_entries`,
`_internal.ole_decoded_formats`, `_internal.controls`,
`_internal.nested_objects` and `_internal.conversion_diagnostics`.

The application adds `_internal.ole_map`, `_internal.cell_links` and
`_internal.v_cell_attachments`. These tables provide a SQL equivalent of the
CSV and attachment-folder map.

The analytical worksheet projection is bounded by `--max-projection-cells` (default 5 million cells across the workbook). If it is reached, the complete source BLOB and physical XLSX cell catalog are still retained, while the report marks the analytical projection as truncated and the conversion as incomplete.

The library also exports `_internal.xlsx_structures` for worksheet/workbook metadata and `_internal.conversion_diagnostics` reports XML structure skips/truncations separately from raw source preservation. A caller embedding the app from Python can supply an `OleFormatRegistry` via `run_conversion(..., registry=my_registry)` and a `SignatureRegistry` via `signature_registry=...`; no library changes are needed for new vendor parsers.
The package relationship graph is separately available in `_internal.xlsx_relationships`; broken or unread relationship targets are not reported as fully complete.

## Completeness and preservation

The process distinguishes exact source preservation from completeness of
materialized catalogs. If a ZIP part, embedded object, or CFB stream is skipped
because of a read error or configured size limit, the output report marks the
conversion incomplete and explains why. Unknown OLE formats are not considered
data loss: their original embedded bytes and CFB streams remain available, and
the parser status reports that they were kept opaque.

The application never executes embedded files, macros, COM objects or external
links. External links are recorded and linked, but are not fetched.
