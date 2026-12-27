# Database-neutral inventory contract

`xlsxopc` is the reader, `olecore` is the optional CFB/OLE reader, and
`xlsxcontract` is the bridge contract. None of these packages imports a
database driver or defines a destination schema. A consuming project
implements `CatalogSink` for its chosen database.

## Minimal integration

```python
from xlsxcontract import write_xlsx_inventory
from my_project.database_sink import MyDatabaseSink

with MyDatabaseSink(connection) as sink:
    report = write_xlsx_inventory("input.xlsx", sink)

if not report.complete:
    print(report.incomplete_reasons)
```

The sink implements exactly four operations:

- `begin(source)` — start an atomic import and persist the original source row.
- `write(record)` — persist each typed inventory record.
- `commit()` — make the import visible.
- `rollback()` — discard all writes from the current import after an error.

`write_xlsx_inventory()` prepares the inventory, calls `begin`, sends records
in dependency order, then commits. If a write or commit raises, it calls
`rollback` and re-raises the original exception. The sink owns transaction
semantics and all database-specific SQL, types, indexes and foreign keys.

## Records and keys

`CONTRACT_VERSION` identifies the record contract. Every record is scoped by
`source_id`. By default `source_id` is the SHA-256 of the original XLSX bytes;
pass an explicit `source_id` when identical files should be separate imports.

| Record | Suggested key | Purpose |
|---|---|---|
| `SourceRecord` | `source_id` | Original XLSX ZIP bytes, name, size and SHA-256. |
| `PackagePartRecord` | `(source_id, part_name)` | Each uncompressed OPC part, content type, ZIP metadata, original BLOB and read status. |
| `SheetRecord` | `(source_id, sheet_index)` | Worksheets and chart sheets, sheet ID, visibility and relationship. |
| `RelationshipRecord` | `(source_id, relationship_part, ordinal)` | Every OPC relationship, full URI, target, external flag and validation status. |
| `CellRecord` | `(source_id, sheet_part, cell_reference)` | Physically stored cell values, formulas, types and shared-string metadata. |
| `StructureRecord` | `(source_id, source_part, ordinal)` | Generic XML element paths, attributes, text and relationship annotations. |
| `EmbeddedObjectRecord` | `(source_id, object_id)` | Object relationship, type, placement and `target_part` reference. |
| `ControlRecord` | `(source_id, control_id)` | ActiveX/Form Control metadata and references to XML/binary/property parts. |
| `DiagnosticRecord` | `(source_id, diagnostic_id)` | Incomplete, invalid, skipped or informational conditions. |
| `CfbContainerRecord` | `(source_id, part_name)` | Optional CFB inventory summary for an embedded package part. |
| `CfbDirectoryRecord` | `(source_id, container_part, directory_id)` | Optional standard CFB Directory entry metadata. |
| `CfbStorageRecord` | `(source_id, container_part, path)` | Optional CFB Storage path and metadata. |
| `CfbStreamRecord` | `(source_id, container_part, path)` | Optional CFB Stream path, size, hash and read status. |

References use the exact, case-sensitive OPC part name. For example,
`EmbeddedObjectRecord.target_part` references
`PackagePartRecord.part_name`; `ControlRecord.binary_part` references the
ActiveX binary part. External relationships have no internal part reference
and retain their external target as text.

## Binary ownership and losslessness

- `SourceRecord.raw_blob` is the byte-for-byte original XLSX file.
- `PackagePartRecord.raw_blob` is the uncompressed byte-for-byte content of
  that ZIP member. It is the default canonical owner for embedded payloads.
- Embedded object, control and relationship records contain metadata and
  part references only; they do not repeat object, icon, ActiveX or properties
  BLOBs.
- CFB records refer to their containing package part. `CfbStreamRecord.raw_blob`
  is absent by default and can be enabled explicitly with
  `include_cfb_stream_blobs=True` when the destination intentionally wants a
  second, extracted stream representation.
- A part skipped because of `max_part_size` remains catalogued with its
  declared size and explicit status/error. A skipped BLOB is never represented
  as an empty byte string.

Consumers should create foreign keys from the object/control/CFB records to
the package-part table and should not silently replace an original package
part with a parsed OLE payload. The original source row remains the canonical
reconstruction source.

## Completeness and unknown content

`InventoryReport.complete` is false when a required package part,
relationship, XML structure, object target, control part or requested CFB
stream could not be fully catalogued/materialized. `incomplete_reasons` gives
the normalized reason codes; `DiagnosticRecord` carries per-record details.

An `object_kind="unknown"` is not itself a failure: the relationship and
target part are retained, and an informational diagnostic is emitted. The
sink must not discard unknown record kinds or unknown relationship URIs.
External targets are recorded but never fetched.

## Optional CFB inspection

By default, importing an XLSX does not import `olecore` and does not inspect
CFB/OLE bytes. Set `InventoryOptions(inspect_cfb_parts=True)` to inventory
embedded parts whose content begins with the CFB signature. This requires
`pip install olecore-xlsx[ole]`. It emits standard directory, Storage and
Stream records only; it does not invoke format-specific MSG/MSI/BIFF/VBA
parsers or execute embedded content.

```python
from xlsxcontract import InventoryOptions, write_xlsx_inventory

report = write_xlsx_inventory(
    "input.xlsx", sink,
    options=InventoryOptions(
        inspect_cfb_parts=True,
        include_cfb_stream_blobs=False,
    ),
)
```

## Contract implementation requirements

A conforming destination adapter should:

1. Store the source and package-part BLOBs exactly, preserving null versus
   skipped/error statuses.
2. Enforce uniqueness using the suggested keys and preserve `source_id` on
   every record.
3. Resolve `target_part`, `control_part`, `binary_part`, `properties_part`
   and `container_part` as references, not copied bytes.
4. Store unknown kinds and diagnostics without rejecting the import.
5. Make `begin`/`write`/`commit` atomic and make `rollback` safe after a failed
   write.
6. Preserve the contract version and the full Relationship Type URI.

The contract deliberately does not prescribe SQL, table names, data types,
ORMs, primary-key syntax, JSON storage, or a database vendor. Those decisions
belong to the consuming project.
