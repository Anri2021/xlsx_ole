# Changelog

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
