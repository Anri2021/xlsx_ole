# XLSX to DuckDB application

This application uses the standalone `xlsxopc` reader and `xlsxduckdb`
adapter. It catalogs package relationships and object types, preserves
original embedded-part bytes, and does not open or decode OLE, CFB, ActiveX,
or vendor payload formats.

## Outputs

Given an input workbook, the application creates:

- `<workbook>_fixed.xlsx` — a convenience copy with supported embedded OLE
  presentation nodes removed and cell links added. The source workbook is
  never modified.
- `ole_map.csv` — one row per embedded or linked object, including its OPC
  relationship, location metadata, original byte size and SHA-256.
- `attachments/` — the exact bytes of each internal embedded target part,
  organized by worksheet, row and column. No stream is selected from inside
  the object, and no extracted payload replaces the original object.
- `<workbook>.duckdb` — the original XLSX BLOB, ZIP-part BLOBs, OPC
  relationships, sheet catalog, embedded-object catalog, physical cells and
  XML structures, plus analytical worksheet projections and application links.

The canonical source is `_internal.source_workbook.raw_blob`. Each embedded
object is linked to its original package part through
`_internal.embedded_objects.target_part`; the bytes themselves are stored
once in `_internal.xlsx_package_parts.raw_blob`. Unknown object types are
retained with `object_kind='unknown'`. External relationships are recorded as
references and are never fetched.

The application does not use ProgID as its primary classifier. Classification
uses the full OPC Relationship Type, package Content Type and package location.
ProgID is retained only as descriptive metadata.

## Install and run

From a source checkout:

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

The important lossless/catalog tables are:

- `_internal.source_workbook` — complete original XLSX bytes and source hash.
- `_internal.xlsx_package_parts` — every ZIP part, its metadata and original
  uncompressed BLOB when materialized.
- `_internal.xlsx_relationships` — full OPC relationship URIs, targets,
  external flags and validation status.
- `_internal.xlsx_sheets` — sheet ID, visibility state, relationship ID/type
  and original part path, including chart sheets.
- `_internal.embedded_objects` — one row per object-bearing relationship,
  including unknown targets and a direct link to the package-part BLOB.
- `_internal.xlsx_cells` and `_internal.xlsx_structures` — physical cell,
  formula and XML-structure inventories.
- `_internal.conversion_diagnostics` — materialization and projection limits.

The application adds `_internal.ole_map`, `_internal.cell_links` and
`_internal.v_cell_attachments`. The legacy `_internal.attachments` mapping
is retained for compatibility; its `raw_blob` is the original embedded part
and `payload_blob` is not populated by this parser-free path. Legacy CFB/OLE
inspection tables are present for schema compatibility but are not populated
by the XLSX conversion.

The analytical worksheet projection is bounded by
`--max-projection-cells` (default five million cells across the workbook).
This projection is for convenient SQL queries, not a 1:1 representation of
Excel's full presentation model. The original workbook and package-part
catalog remain separate from that projection.

## Parser boundary

The normal application path never calls `parse_ole()`,
`read_attachments()`, or `select_xlsx_attachment_payload()`. It does not
interpret `CONTENTS` streams, Ole10Native payloads, Property Sets, Monikers,
VBA, MSG, MSI, BIFF, or vendor-defined streams.

If a user needs to inspect an embedded file, the original bytes can be read
from `_internal.xlsx_package_parts` or the `attachments/` directory and
opened by a separate tool. The legacy OLE inspection APIs remain available as
an explicit, separate workflow; they are not part of XLSX-to-DuckDB conversion.

The application never executes embedded files, macros, COM objects or
external links.
