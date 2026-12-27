# Architecture: parser-free XLSX/OPC and generic CFB/OLE

The repository has three intentionally independent layers.

## 1. XLSX/OPC inventory

The xlsxopc package reads the ZIP container, Content Types, package Relationships, workbook/sheet declarations, worksheet cells, XML structures, and object relationships. It inventories internal and external targets, including embedded OLE/package targets, images, charts, drawings, ActiveX, VML/Form Controls, and unknown relationship types.

It does not inspect the bytes of an embedded target. Internal targets are represented by their canonical package part, size, SHA-256, and read status. read_xlsx_object_blobs() returns the exact original target-part bytes for internal relationships only. External targets remain references and are never fetched.

## 2. DuckDB adapter

The xlsxduckdb adapter consumes xlsxopc records and builds DuckDB analytical projections. The complete input file is stored in _internal.source_workbook.raw_blob. Each package part is stored once in _internal.xlsx_package_parts.raw_blob. _internal.embedded_objects contains metadata and target_part references; it does not duplicate the part BLOB.

Additional tables hold sheets, physical cells, XML structures, OPC relationships, controls, orphan relationships, and conversion diagnostics. Worksheet tables are analytical projections and do not replace the source XLSX BLOB.

No CFB/OLE parser, document-format parser, plugin registry, native-stream extractor, or payload selector is called during conversion. The application under applications/xlsx_to_duckdb also uses only xlsxopc and xlsxduckdb.

## 3. Generic CFB/OLE inspection

olecore is an optional, separate inspection library. read_cfb_catalog() enumerates CFB Directory records, Storages and Streams, retaining their paths, metadata, sizes, hashes, and original bytes. Unknown streams remain opaque.

parse_ole() adds readers for public OLE records defined by Microsoft, including CompObj, Ole, Ole10Native/Package, and OlePresNNN. The package also provides bounded readers for MS-OLEPS Property Sets, common Monikers, and OLE 1.0 object records. These are container or published-record structures, not parsers for higher-level document formats.

There are no built-in MSG, MSI, BIFF/XLS, VBA, EMF, or vendor-private stream decoders. The generic CFB catalog is the stable boundary: callers can pass an original stream BLOB to an external program or their own format-specific parser. Such interpretation cannot alter or replace the catalogued source bytes.

## 4. Preservation and safety invariants

- The source XLSX BLOB is retained byte-for-byte.
- Each internal OPC target is represented by its original package part; no alternate Stream or parser-derived payload replaces it.
- Unknown object relationships and package parts remain catalogued.
- External targets are recorded as references and never downloaded.
- CFB Stream bytes remain associated with their original full paths.
- OLE/CFB readers do not execute embedded programs, macros, or commands.
- Size, ZIP-entry, XML, stream, directory, and projection limits are explicit.
- Missing or skipped data is reported as incomplete, not represented as a successful empty read.

## 5. Package boundaries and compatibility

New code should import XLSX functionality from xlsxopc and conversion from xlsxduckdb. The legacy olecore.xlsx and olecore.xlsx_catalog modules remain thin re-export shims; their implementations live in xlsxopc.

The legacy olecore.duckdb_export module is a deprecated re-export shim for xlsxduckdb and has no OLE inspection mode. Dedicated document-format parsers and their dependency extras have been removed from this distribution.
