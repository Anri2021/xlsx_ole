# Architecture: database-neutral XLSX inventory and independent readers

The repository separates the format readers, the neutral interchange contract, and database-specific adapters.

## 1. `xlsxopc`: source-format library

`xlsxopc` reads the XLSX ZIP/OPC package and catalogs package parts, Content Types, Relationships, workbook and sheet declarations (including chart sheets), physical worksheet cells, XML structures, object-bearing relationships, external targets, OLE placements, ActiveX controls and VML/Form Controls.

It does not parse embedded document formats. Every package part is retained with its original uncompressed bytes, hash, size, ZIP metadata and read status, subject to explicit limits. Unknown relationships remain records and their target parts remain available.

`read_xlsx_manifest(..., include_blobs=False)` exposes placement/control metadata without loading duplicate embedded payloads. Referenced XML needed to identify control type is still read under the XML size limit. The canonical bytes remain in the package-parts inventory.

## 2. `olecore`: optional CFB/OLE library

`olecore` independently catalogs generic CFB Directory entries, Storages and Streams, and reads public OLE records such as CompObj, Ole, Ole10Native/Package, OlePresNNN, Property Sets, Monikers and OLE 1.0. It contains no parsers for MSG, MSI, BIFF/XLS, VBA, EMF or vendor-private formats.

Normal XLSX inventory does not import or execute `olecore`. The contract can optionally inspect embedded parts whose content begins with the CFB signature; this emits CFB metadata and Stream references. Extracted Stream BLOBs are opt-in because the containing CFB package-part BLOB is already preserved.

## 3. `xlsxcontract`: database-neutral bridge

`xlsxcontract` contains immutable typed records and the `CatalogSink` Protocol. `write_xlsx_inventory(source, sink)` snapshots the source, creates the full source-side inventory and sends records to the destination in dependency order. The source and package-part records own the BLOBs; object, control and relationship records carry part references.

The sink contract is `begin(source)`, `write(record)`, `commit()`, and `rollback()`. It contains no database driver, SQL, schema, ORM, connection or vendor-specific behavior. A consuming project decides its own tables and types and must implement this protocol to use the universal transfer path.

The default source key is the source SHA-256. Consumers can supply an explicit `source_id` where identical source bytes represent separate import instances. Record identities are scoped by source ID and stable part/relationship/sheet/cell/object/control keys.

## 4. Database-specific adapters

`xlsxduckdb` is an optional DuckDB adapter for ready-to-query worksheet projections. It is deliberately separate from `xlsxopc` and `xlsxcontract`; its schema is not the universal contract. `examples/sqlite_contract_sink.py` demonstrates a small DB-API sink without adding SQLite to the helper libraries as a required dependency.

`applications/xlsx_to_duckdb` is a standalone application and export workflow. It is not the interchange contract.

## 5. Binary ownership and referential integrity

- `_internal` tables in the DuckDB adapter store each OPC part BLOB once in `xlsx_package_parts`.
- `_internal.embedded_objects` stores `target_part`, relationship/content metadata and cell/shape placement, not a second BLOB.
- `_internal.controls` stores `control_part`, `binary_part` and `properties_part` references, not copies of those BLOBs.
- `xlsxcontract.PackagePartRecord` is the canonical BLOB owner. Consumers should make `EmbeddedObjectRecord.target_part`, control part fields and CFB `container_part` foreign keys to it.
- `CfbStreamRecord.raw_blob` is absent by default. If a target database deliberately wants extracted Streams as separate BLOBs, it can opt in and model that as a derived representation linked back to the original container part.
- External targets are recorded as strings and never downloaded.

## 6. Completeness and safety

Size/entry/XML/structure/stream limits are explicit. Missing, malformed or skipped parts are retained with status and diagnostics; the inventory report marks such imports incomplete. Unknown object kinds are preserved and reported informationally, not discarded. No embedded program, macro or external link is executed.

The libraries provide complete package-level preservation/inventory within documented limits, not semantic decoding of every Excel or vendor-private feature. XLSB and encrypted Office packages are outside the XLSX/OPC reader's current scope.
