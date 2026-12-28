# Changelog

## 0.30.0 — 2026-12-28

### Added
- Add a packaged CUE schema for adapter TargetCapabilities so capability profiles can be validated declaratively.
- Require adapters that advertise capabilities to guarantee transactional writes before database conversion begins.
- Clarify that the DAG explode operator currently expands list columns; map-specific key/value expansion is not claimed.


## 0.29.0 — 2026-12-28

### Added
- Stream large `sharedStrings.xml` parts into a temporary SQLite lookup index instead of an in-memory XML tree/list.
- Add an independent `max_shared_strings_size` limit and expose it through `InventoryOptions`.
- Ensure the shared-string staging index is removed on normal completion, errors, and early generator close; preflight the first cell before opening the sink transaction.
- Extend the large-XLSX benchmark to generate unique shared strings and measure disk-backed lookup memory/time.


## 0.28.0 — 2026-12-28

### Added
- Extend declarative DAG execution with list-column explode (including outer semantics), window ranking/offset/aggregate functions, conditional expressions and whitelisted scalar casts.
- Add CUE schemas, compiler validation, DataFusion integration tests and documentation for the extended operators.

### Preserved
- DAG expressions remain structured AST nodes; arbitrary SQL fragments and untrusted SQL type names are not accepted.
- Existing plan version 1 remains compatible; the new operators are additive.


## 0.27.0 — 2026-12-28

### Added
- Add optional Excel cell value semantics using workbook date-system and style number formats.
- Preserve physical values/formulas while interpreting strings, booleans, errors, numeric decimals, dates, times and durations.
- Handle the Excel 1900 date-system compatibility serial 60 explicitly and support the 1904 date system.


## 0.26.0 — 2026-12-28

### Added
- Add adapter TargetCapabilities with contract preflight checks for model kinds, logical types, keys, uniqueness, relationship cardinality and referential integrity.
- Add model_version to DatabaseContract and backward-compatibility analysis for entity, field, key and relationship evolution.

### Preserved
- Adapter capability declarations are optional for custom sinks; existing custom adapters retain their prior behavior.
- Schema evolution analysis is descriptive and does not apply vendor-specific migrations.

## 0.25.0 — 2026-12-28

### Added
- Stream worksheet object/control descriptor discovery with incremental XML parsing, instead of materializing a full worksheet XML tree.
- Add a separate `max_worksheet_xml_size` resource cap; by default worksheet size is bounded by the total uncompressed ZIP package limit, while `max_xml_size` remains for smaller metadata XML parts.
- Extend the large-workbook benchmark to accept an explicit worksheet XML cap.
- Enforce SQLite referential integrity for graph/document relationships: endpoint existence checks, restricted delete of referenced entities, and protected candidate-key updates.
- Validate list element and map value nullability recursively against Arrow schemas and actual RecordBatch values, including sliced arrays and null parent containers.

### Changed
- Restrict `xlsxcontract` and `xlsxflow` to standard XLSX/ZIP/OPC records and controls.
- Remove CFB/OLE inspection records, options and stream parsing from the XLSX inventory contract. The standalone `olecore` compatibility package remains separate and is not part of XLSX conversion.
- Preserve embedded package parts as opaque bytes and OPC references only.
- Clarify source retention for both in-memory and file-backed snapshots.

## 0.24.0 — 2026-12-28

### Added
- Declarative CUE contracts for target relations and general database models: relational, document, graph, key/value, columnar and hybrid.
- Recursive Arrow-native logical types: decimal, list, struct and map, with nested schema and nullability validation.
- Substrait plan export and DataFusion execution for declarative relational DAGs.
- DatabaseArrowSink protocol and a SQLite reference adapter for entity/relationship contracts, candidate keys and relationship cardinality.
- File-backed exact source snapshots, chunked SHA-256 hashing, direct path-based XLSX/OPC ZIP/XML reads and incremental SQLite BLOB persistence.
- Decimal casts in declarative mapping plans, including TRY_CAST under the null conversion policy.
- Synthetic large-XLSX ingestion benchmark reporting elapsed time, source size, cell count and peak RSS.

### Preserved behavior and scope
- The base XLSX/OPC reader remains dependency-free; Arrow/DataFusion and CUE CLI are optional.
- The original XLSX is retained byte-for-byte. Embedded package parts remain opaque payloads; no embedded-format parsers are introduced.
- The existing DuckDB application and compatibility modules remain available.
