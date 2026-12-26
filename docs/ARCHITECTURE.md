# Architecture

olecore separates the generic CFB container catalog from standard OLE record parsing, optional vendor/application parsers, XLSX package relationships, cell mapping, and database adapters. The common path should require one function call; the registry is only needed for application/vendor-specific streams.

## 1. Generic CFB container layer

`cfb.py` is format-agnostic. It validates the fixed CFB v3/v4 header and uses olefile for Directory/FAT/MiniFAT/DIFAT traversal. Header validation also enforces the null Header CLSID, complete 512-byte/4,096-byte header sector, zero v4 header padding, regular-sector first Directory pointer, header DIFAT entries and minimum DIFAT capacity. The file length must also be the complete header sector plus an integer number of complete data sectors; a partial trailing sector is rejected and the exact byte length is exposed in container metadata. The 0x003E minor version recommendation and a missing MiniFAT pointer when its count is zero are retained as warnings rather than hard failures. `read_cfb_catalog()` is a public entry point that does not parse any OLE record or vendor format. Its `CfbCatalog` contains:

- every reachable Storage and Stream with the original path;
- a supplemental raw 128-byte Directory-entry inventory, including unreachable/orphan entries, Directory IDs, red-black sibling/child links, entry type/color, CLSID, State Bits, FILETIME values, starting sector and stream-size fields;
- CLSID and created/modified timestamps when available;
- the exact source CFB bytes;
- raw Stream bytes (both as a stream record BLOB by default and in the path-keyed `stream_data` map);
- Stream size, SHA-256, read_status and parse_error;
- catalog completeness versus content completeness counters.

The two completeness flags mean different things: `stream_catalog_complete` means olefile enumerated the full Directory; `stream_content_complete` means all Stream bodies were read. A size-limited or damaged Stream remains catalogued with its path and declared size, and is not silently presented as empty.

The optional `max_stream_bytes` and `max_total_stream_bytes` limits are checked against directory sizes before reading, and stream reads are bounded when the size is unknown. The raw Directory inventory is capped at 100,000 entries by default through `max_directory_entries`; set it to `None` for an uncapped scan. `directory_entry_catalog_complete`, `directory_entry_catalog_truncated`, and `unreferenced_directory_entry_ids` make partial and orphaned inventories explicit. The raw Directory pass does not traverse FAT chains; `olefile` remains responsible for reading the allocation tables. The catalog then walks the already-decoded FAT/MiniFAT arrays with cycle, reserved-marker, out-of-range, and declared-length checks. Regular sector IDs and MiniFAT sector IDs are retained separately, with MiniFAT IDs translated through the Root MiniStream's FAT chain to offsets in the original CFB byte stream. Allocation anomalies are reported in `sector_chain_anomalies` and are never treated as successful content reads. A second ownership pass compares every sector in each normal FAT chain and each MiniFAT chain, and includes the Directory stream and MiniFAT table as system allocations. It detects shared sectors between entries, overlaps with system chains, and references to FAT/DIFAT-reserved sectors. It also cross-checks the number of FATSECT/DIFSECT markers against the declared FAT/DIFAT sector counts in the CFB header. Finally, it scans only physically present sectors and the Root MiniStream's actual mini-sector capacity for allocated FAT/MiniFAT units with no known Directory or system-chain owner. Such orphan allocations are surfaced as forensic anomalies, not discarded; DuckDB writes them to `_internal.ole_allocation_anomalies`. Per-entry overlap details are in `sector_chain_overlap_errors`; aggregate results are exposed through `sector_chain_overlap_anomalies`, `sector_chain_reserved_sector_anomalies`, and `sector_chain_ownership_audit_complete`. Chain lengths greater than the minimum required by a stream's declared size are recorded as over-allocation, not corruption, because MS-CFB requires allocated length to be greater than or equal to the stream size. The Directory pass also validates left/right/child targets, self-links, references to empty or out-of-range records, duplicate incoming references and graph cycles. Each Storage/Root child tree is checked for a black root, red-parent/red-child violations and equal black height. The tree walk also enforces the MS-CFB binary-search ordering rule (Name Length first, then simple-uppercase UTF-16 code units) and detects duplicate sibling names. Unicode casing cases that cannot be compared reliably with Python's full-case API are counted as unresolved, rather than incorrectly accepted or rejected. Record-level validation checks the allowed object types, the single Root Entry at ID 0, name restrictions, Storage reserved fields, and zero CLSID/FILETIME fields for Streams. Compatibility recommendations such as zero Stream State Bits and zero version-3 high size DWORDs are reported as warnings. Partial inventories report unresolved pointers and never claim complete tree validation. Path reachability is tri-state: `True` means reachable, `False` means confirmed orphan when the root tree is available, and `None` means the path index itself is unavailable. Per-entry diagnostics are stored in `CfbDirectoryEntry.link_errors`; aggregate validity is exposed by `directory_link_graph_valid` and `directory_tree_valid`. The audit is iterative and bounded by the configured Directory-entry limit. Default `None` means no CFB stream limit. The caller can set `include_stream_blobs=False` to avoid a duplicate BLOB on each StreamRecord while keeping the catalog's `stream_data` map for the current processing pass. The record validator enforces allowed Object Types (0, 1, 2, 5), the single Root Entry at Directory ID 0, the `Root Entry` name, UTF-16 name constraints, and object-specific reserved fields. Storage start-sector/size fields and Stream CLSID/creation/modified time fields must be zero. Stream State Bits and non-zero version-3 high size DWORDs are surfaced as compatibility warnings, not hard failures, because readers must tolerate legacy version-3 files.

All original CFB bytes remain in `CfbCatalog.raw_blob`. olefile supports reading existing files and fixed-size updates to existing streams; it is not a variable-length CFB writer.

## 2. Standard OLE record layer

Core bounded parsers cover the standard MS-OLEDS records used by embedded and linked objects:

- CompObj: ANSI and Unicode user type and clipboard format.
- Ole: embedded/linked object state, moniker records, CLSID, display name and FILETIME fields. Common File/URL/Item/Anti/Composite/Pointer moniker classes are identified; URL hints are non-resolving, and version-specific paths remain opaque.
- Ole10Native / Package: native payload, declared sizes and ANSI path/name fields. ANSI decoding requires an explicit caller codec.
- OlePresNNN: clipboard presentation envelope, DVTARGETDEVICE offsets/names, format-specific logical extents, DIB header dimensions and table of presentation entries. Width/height are never labelled as universal pixels or HIMETRIC.
- OLE 1.0 object records and RTF object extraction through oletools.

Parsing helpers check offsets and sizes before every read. A malformed record is reported with its stream path; the original CFB Stream remains available in the stream catalog.

## 3. Optional format parser layer

CFB is a generic structured-storage container. It permits arbitrary application-defined Storage and Stream entries, so no parser can infer the meaning of every vendor stream from the CFB wrapper alone.

`parse_ole()` first builds the generic CFB catalog, then parses standard OLE records and finally runs any explicitly registered schemas/decoders. A registered parser may return a Payload, name/text, metadata only, or a combination. Its output is additive: the source Stream bytes, path, size, hash and directory metadata are retained independently. Parser errors are added to the result's error list; they do not remove the source Streams.

A single-stream schema can use StreamFormatSpec with any parser exposing `parse(bytes)`; optional `storage_clsid` and `max_input_bytes` constrain matching. construct is an optional convenient schema engine. Multi-stream formats implement PayloadDecoder and should state their `source_streams` so provenance is explicit. The registry never guesses a vendor format from arbitrary stream names.

## 4. XLSX/OPC layer

xlsx.py is standard-library-only. It resolves package-root and part-relative OPC relationships, reads embedded OLE/package bytes and icon images, and retains external links and orphaned/unplaced objects. It applies configurable ZIP entry, cumulative uncompressed-size, XML-part and embedded-blob limits before loading parts; duplicate/non-canonical ZIP paths are rejected. Oversized payload parts remain catalogued with a read_error instead of being materialized.

For placement it reads objectPr/anchor coordinates and correlates shape IDs through DrawingML graphic frames and VML client data. Start and end cells and both offsets are retained; coordinates exposed to callers are one-based. ActiveX controls and classic VML Form Controls are both inventoried; VML ClientData fields (including Checked/FmlaLink) are retained as metadata. When no supported anchor is available, row/column remain null; no cell location is fabricated.

## 5. Database-neutral mapping and DuckDB

table_mapping.py converts attachment results into a database-neutral record. The DuckDB adapter uses typed scalar columns and stores an OLE-bearing cell as:

    STRUCT(value <excel-type>, ole STRUCT(...)[])

The `_internal.attachments` table keeps all attachments, including those with no supported cell placement or external-only relationships. `_internal.ole_directory_entries` retains physical CFB Directory metadata, orphan entries, FAT/MiniFAT IDs, mapped file offsets, and allocation status; `_internal.ole_streams` and `_internal.ole_storages` include their matching Directory IDs. `ConversionReport.sector_chain_anomaly_count` reports incomplete or malformed chains. Original embedding bytes and any extracted payload remain separate BLOB columns; shape ID, anchor kind, start/end cells and offsets are also retained.

The adapter also writes the exact input ZIP/XLSX file bytes to `_internal.source_workbook.raw_blob`, with the original file name, byte size and SHA-256. This is the canonical lossless copy of the complete OPC package, including parts not yet interpreted by olecore. The per-sheet DuckDB tables/views are analytical projections (for example, `header_row` may be used to derive column names); they are not a lossless representation of every Excel cell/style/workbook feature. The source BLOB is retained so the original workbook can be reconstructed byte-for-byte.

## 5a. Full XLSX package and physical cell catalogs

`xlsx_catalog.py` is a reusable, standard-library-only companion to the OPC relationship reader. `read_xlsx_package_parts()` catalogs every non-directory ZIP member, resolves Content Types, records compressed/uncompressed sizes, CRC32 and SHA-256, and keeps each part BLOB subject to an explicit per-part limit. `read_xlsx_cells()` catalogs every physically serialized worksheet cell, including raw formula text and formula attributes, style index, raw cached value, shared-string index and resolved text. These catalogs are exported to `_internal.xlsx_package_parts` and `_internal.xlsx_cells`.
`read_xlsx_structures()` additionally catalogs non-cell XML structure across workbook, worksheets, styles, shared strings, tables, drawings, VML, comments and other XML parts. `_internal.xlsx_structures` retains element paths, attributes, text, relationship IDs and resolved relationship targets; this includes merges, hyperlinks, row/column settings, views, protection, validations, conditional formatting, print settings, and workbook names. XML parse errors, part-size skips and element-limit truncations are represented explicitly and make the structural conversion incomplete.
`read_xlsx_relationships()` catalogs every OPC `.rels` entry in `_internal.xlsx_relationships`, including root/workbook/worksheet/drawing/table/control relationships and external targets. Missing attributes, invalid internal targets, malformed XML and size-limit skips are explicit statuses and make the relationship catalog incomplete.

The full original XLSX byte stream remains in `_internal.source_workbook.raw_blob`. Package-part BLOBs and cell records are queryable projections, not replacements for the original package. A skipped part or CFB stream is explicitly recorded and makes `ConversionReport.conversion_complete` false. Unknown parts/formats are still retained as raw bytes.

## 5b. Standalone conversion application

The reusable library remains under `src/olecore`. The concrete workflow matching the former two scripts is kept separately in `applications/xlsx_to_duckdb`. It calls the public manifest/attachment APIs, chooses a parser payload or raw fallback, writes per-object files and `ole_map.csv`, removes OLE presentation nodes from a copy of the workbook, adds `OLE_XXXX` identifiers and relative hyperlinks, and invokes the library DuckDB adapter on the untouched source workbook. It adds application-specific `_internal.ole_map`, `_internal.cell_links` and `_internal.v_cell_attachments` tables.

The fixed workbook is a convenience artifact. Only the original XLSX BLOB is promised to be byte-for-byte identical; edited worksheet XML in the fixed copy is serialized and may differ in whitespace/prefix formatting. Formula cells are not overwritten with tokens; they retain their formulas and receive a hyperlink whose tooltip contains the OLE identifiers.

## 6. Write APIs

build_stream() serializes one schema-defined stream.

OleFileStreamPatcher / patch_compound_file() copy the original file to a temporary path and update existing streams only when replacement size is identical. This deliberately delegates the CFB sector bookkeeping to olefile and respects its fixed-size write contract.

CfbpyCompoundFileBuilder is an optional adapter for creating a new CFB v3 file from a tree of paths and stream bytes. It reopens the result with olefile and performs byte-for-byte stream verification. It is not a general CFB v4 editor and does not preserve original directory metadata.

## Extended format readers

- `property_sets.py` reads the MS-OLEPS stream header, section descriptors, property tables, CodePage and Dictionary entries, aligned scalar/vector values and common VARTYPEs (BSTR, LPSTR/LPWSTR, FILETIME, CY, DECIMAL, CF, CLSID, VersionedStream and indirect stream/storage references). Unsupported values retain bounded raw bytes. The default stream limit is 2 MiB; callers may explicitly pass `max_size=None`. The legacy `olefile.getproperties()` result remains for compatibility and the richer parser is exposed separately as `property_sets_detailed`.
- `cfb.py` is the generic, reusable reader. `read_cfb_catalog()` can be used without invoking any semantic parser; `parse_ole()` composes it with the standard OLEDS readers and optional extensions.
- `monikers.py` identifies common File, URL, Item, Anti, Composite and Pointer Monikers. URL/Item textual hints are non-resolving; FileMoniker's versioned path structure remains opaque rather than being guessed. The parser never follows references.
- `biff_drawing.py` inventories BIFF OBJ, MSODRAWING/MSODRAWINGGROUP and immediate CONTINUE fragments, parses Escher containers, and extracts ftCmo object IDs, Shape IDs and ClientAnchor coordinates. OBJ IDs are correlated only when an exact Escher Shape ID match exists; the parser deliberately does not invent a one-to-one mapping to CFB storages when a producer omits the required identifiers.
- The XLSX reader catalogs ActiveX and classic VML Form Controls, their XML, binary persistence, ctrlProp parts and VML ClientData properties. Raw control bytes and normalized fields are stored in `_internal.controls`; OLE/package relationships not referenced from an object node are retained as `_internal.orphan_relationships`.
- CFB payloads nested in native OLE objects are parsed recursively with depth, byte-size and SHA-256 cycle/duplicate guards. The default depth is one nested container. Parent IDs are attached to nested object records.

These readers increase coverage of public structures, but cannot guarantee semantic decoding of every vendor-private storage, undocumented ActiveX persistence version, malformed Escher stream, or arbitrary package embedded in a workbook. This does not affect the generic CFB contract: an unknown format remains fully present as raw Storage/Stream catalog data unless the caller explicitly sets a read limit or disables BLOB copies. XLSX package resource limits default to 100,000 entries, 512 MiB cumulative uncompressed bytes, 16 MiB per XML part and 64 MiB per binary part; callers can override these on the manifest/attachment/DuckDB APIs.

## Invariants

- Preserve the exact input container bytes as OleParseResult.raw_blob.
- Preserve each CFB stream's bytes and full path unless the caller disables stream blob copies.
- Preserve original embedded bytes separately from decoded payload.
- Unknown values remain None / opaque, not guessed.
- An XLSX relationship, a CFB signature and a detected embedded payload type are separate facts.
- Never execute embedded documents, scripts or macros.

## 7. High-level document decoders

`document_formats.py` adds a common `parse_document()` entry point and a shared `DocumentParseResult` / `DocumentRecord` model.

- MSG uses `extract-msg` for message properties, text/HTML/RTF bodies and attachment bytes. Embedded messages are identified as nested records.
- BIFF/XLS uses `xlrd` for BIFF workbook metadata, sheet layout, cell values and cell types. Bounded defaults cap returned values at 100,000 rows and 2,000,000 cells per sheet; truncation is represented in each sheet record. VBA and embedded OLE remain separate decoders because xlrd does not parse them.
- VBA uses `oletools.olevba.VBA_Parser` to detect projects, extract/decompress module source and return static analysis findings. Macro code is never executed. oletools documents format-specific detection limits, including older PowerPoint files.
- MSI uses `msiinfo` from the system-level `msitools` package to enumerate tables and streams, export table data and extract stream bytes. If the optional `pymsi` CLI is installed, its JSON static-analysis command is also invoked. MSI custom actions are inspected, not run.

The one-call dispatcher uses explicit CFB directory markers or OpenXML package entries for automatic detection. A filename extension is only used as a fallback hint when structural detection is inconclusive. Callers can force a decoder with `parse_document(source, format_id="msg")`.

The adapter returns the entire input `raw_blob` even when the format library only decodes a subset of the document. Unknown formats remain opaque. Each adapter uses the most specific installed format library rather than reimplementing the document format in the CFB core.

## 8. Format coverage and intentional limits

- MSG: message envelope/properties and supported attachment classes are decoded through extract-msg. Embedded-message attachments are represented as nested records; their original CFB bytes remain available from the base container layer.
- MSI: table and stream interpretation is delegated to msitools. The optional pymsi analysis is static; custom actions are not invoked and installer state is not simulated. The MSI backend requires the external `msiinfo` executable (pip installation alone is not sufficient).
- BIFF: xlrd supports historical .xls BIFF workbooks, not modern XLSX. Charts, pictures, VBA modules and embedded objects are not extracted by xlrd; those use the OLE/VBA/XLSX layers.
- VBA: olevba supports documented Office, OpenXML and related formats, but its own documentation notes known gaps for certain older PowerPoint VBA layouts. A "no macros" result therefore describes what the selected parser could detect, not a proof that every proprietary container was searched.

No adapter executes file content, VBA, MSI CustomActions or embedded applications.


## Validation and fuzz coverage

GitHub Actions runs the test suite on Python 3.10–3.15, compiles the package, builds source and wheel distributions, installs the wheel, and smoke-tests the public API. The workflow uses current v7 releases of actions/checkout and actions/setup-python. The test extra includes Hypothesis property tests over arbitrary CFB headers, malformed 128-byte Directory records, and random FAT/MiniFAT pointer tables. Generated inputs verify bounded termination, explicit truncation/anomaly states, and the absence of low-level parser exceptions escaping the CFB API.


## 8. Standalone XLSX/OPC and DuckDB boundary

The normal XLSX-to-DuckDB application is implemented by two packages that do
not import `olecore`:

- `xlsxopc` reads ZIP/OPC metadata, Content Types, relationships, sheets,
  cells and XML structures. It catalogs OLE objects, embedded packages,
  ActiveX/Form controls, images, drawings, charts, external references and
  unknown relationship targets. It never parses the bytes of an embedded
  target.
- `xlsxduckdb` is the database adapter. It stores the source XLSX and package
  part BLOBs, and writes normalized sheet and object catalogs. The object table
  references `target_part`; the package-parts table owns the BLOB, avoiding
  duplicate storage.

The application in `applications/xlsx_to_duckdb` uses only these packages.
Its attachment files are exact copies of the original OPC target parts. It
does not call `parse_ole()`, inspect CFB streams, select a `CONTENTS` stream,
or replace an object with a decoded payload. Unknown object types remain
catalogued as `unknown` and their bytes remain available from the package
catalog.

`olecore` remains available as a separate inspection library for callers
that explicitly want CFB/OLE record parsing, Property Sets, Monikers, OLE1,
MSG/MSI/BIFF/VBA or vendor-specific decoders. That inspection workflow begins
with a BLOB obtained from the XLSX/OPC package and is not a dependency of the
normal conversion path. The `.[duckdb]` extra therefore contains only
`openpyxl` and `duckdb`; OLE-specific optional dependencies remain under
their own extras.
