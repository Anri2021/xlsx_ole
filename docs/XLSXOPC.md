# Parser-free XLSX/OPC library

The `xlsxopc` package is a standalone, standard-library-only library for
cataloging XLSX/Open Packaging Conventions (OPC) structure. It has no imports
from `olecore` and does not parse embedded object payloads.

## Public API

```python
from xlsxopc import read_xlsx_sheets, read_xlsx_objects, read_xlsx_object_blobs

sheets = read_xlsx_sheets("book.xlsx")
objects = read_xlsx_objects("book.xlsx")
blobs = read_xlsx_object_blobs("book.xlsx")
```

- `read_xlsx_sheets()` catalogs worksheet and chart-sheet declarations,
  including `sheetId`, visible/hidden/veryHidden state, relationship ID,
  full relationship URI and original part path.
- `read_xlsx_objects()` inventories object-bearing relationships and reports
  the full Relationship Type, Content Type, source/target parts, object kind,
  placement metadata when present, external-reference information, size and
  SHA-256. Unknown vendor relationships are retained as `unknown`.
- `read_xlsx_object_blobs()` returns the exact bytes of internal target parts.
  External targets are never fetched. The returned object identifies the
  package part from which the bytes came.

## Object classification

Classification is based on standard OPC Relationship Type values, Content
Types and package locations. ProgID is metadata only. The catalog recognizes
OLE objects, embedded packages, ActiveX controls, VML form controls, images,
drawings, charts and external references. Unrecognized object relationships
remain visible as `unknown`.

This is a relationship inventory, not a semantic parser. It does not inspect
CFB directories, OLE streams, native payloads, property sets, monikers, VBA or
vendor-specific binary formats.

## Preservation model

The original XLSX file remains the canonical byte-for-byte source. Each
embedded object points to a target part in the package. Its original bytes can
be read without choosing a stream or replacing the object with a derived
payload. In the DuckDB adapter, the package-part table owns the BLOB and the
`_internal.embedded_objects` table references it by `target_part`; this avoids
duplicating the same bytes in a second object table.

The library enforces ZIP member-count and aggregate uncompressed-size limits,
rejects non-canonical member paths, bounds XML parsing, and records missing or
invalid relationship targets rather than fetching external content.
