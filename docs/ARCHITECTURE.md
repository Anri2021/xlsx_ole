# Architecture

olecore separates the compound-file container from OLE object records, embedded-payload decoding, XLSX package relationships, cell mapping, and database adapters. The common path should require one function call; the registry is only needed for application/vendor-specific streams.

## 1. CFB container layer

The CFB directory/FAT/MiniFAT/DIFAT implementation is delegated to olefile. The library enumerates all stream and storage directory entries and retains the stream bytes and directory metadata. It also exposes standard OLE property sets. olefile supports reading existing files and fixed-size updates to existing streams; it is not a variable-length CFB writer.

All parsed bytes are preserved. A failed or unknown stream is represented in the result instead of being silently dropped.

## 2. Standard OLE record layer

Core bounded parsers cover the standard MS-OLEDS records used by embedded and linked objects:

- CompObj: ANSI and Unicode user type and clipboard format.
- Ole: embedded/linked object state, moniker records, CLSID, display name and FILETIME fields. Moniker payloads are retained as raw bytes because moniker subtypes have their own binary schemas.
- Ole10Native / Package: native payload, declared sizes and ANSI path/name fields. ANSI decoding requires an explicit caller codec.
- OlePresNNN: clipboard presentation envelope and table of presentation entries.
- OLE 1.0 object records and RTF object extraction through oletools.

Parsing helpers check offsets and sizes before every read. A malformed record is reported with its stream path; the original CFB Stream remains available in the stream catalog.

## 3. Application payloads

CFB is a generic structured-storage container. It permits arbitrary application-defined Storage and Stream entries, so no parser can infer the meaning of every vendor stream from the CFB wrapper alone.

The core recognizes common legacy document families from exact well-known stream names, and exposes standard property sets. Recognition is descriptive metadata, not a promise to decode every application document model (for example Word binary tables, Excel BIFF internals, Outlook MSG object graphs or MSI database tables). Application-specific decoders are registered explicitly.

A single-stream schema can use StreamFormatSpec with any parser exposing parse(bytes). construct is an optional convenient schema engine. Multi-stream formats implement PayloadDecoder. The registry never infers names or payloads from generic stream names.

## 4. XLSX/OPC layer

xlsx.py is standard-library-only. It resolves package-root and part-relative OPC relationships, reads embedded OLE/package bytes and icon images, and retains external links and orphaned/unplaced objects.

For placement it reads the objectPr/anchor coordinates and attempts shape-ID correlation through DrawingML graphic frames and legacy VML client data. Coordinates exposed to callers are one-based. When no supported anchor is available, row/column remain null; no cell location is fabricated.

## 5. Database-neutral mapping and DuckDB

table_mapping.py converts attachment results into a database-neutral record. The DuckDB adapter uses typed scalar columns and stores an OLE-bearing cell as:

    STRUCT(value <excel-type>, ole STRUCT(...)[])

The _internal.attachments table keeps all attachments, including those with no supported cell placement or external-only relationships. Original embedding bytes and any extracted payload remain separate BLOB columns.

## 6. Write APIs

build_stream() serializes one schema-defined stream.

OleFileStreamPatcher / patch_compound_file() copy the original file to a temporary path and update existing streams only when replacement size is identical. This deliberately delegates the CFB sector bookkeeping to olefile and respects its fixed-size write contract.

CfbpyCompoundFileBuilder is an optional adapter for creating a new CFB v3 file from a tree of paths and stream bytes. It reopens the result with olefile and performs byte-for-byte stream verification. It is not a general CFB v4 editor and does not preserve original directory metadata.

## Extended format readers

- `property_sets.py` reads the MS-OLEPS stream header, section descriptors, property tables, code pages, dictionaries and common scalar/vector VARTYPEs. Unknown values retain their bounded raw bytes. The legacy `olefile.getproperties()` output remains available for compatibility; richer parsed values are exposed separately as `property_sets_detailed`.
- `monikers.py` identifies common File, URL, Item, Anti, Composite and Pointer Monikers. It only emits a non-resolving textual hint; it never follows the reference.
- `biff_drawing.py` inventories BIFF OBJ and Escher drawing records and extracts shape IDs and ClientAnchor coordinates. It exposes stable evidence for correlating OBJ records with CFB storages but deliberately does not invent a one-to-one mapping when a producer omits the required identifiers.
- The XLSX reader also catalogs ActiveX/Form Control relationships and their XML, binary persistence and ctrlProp parts. Raw control bytes are stored in `_internal.controls`; OLE/package relationships not referenced from an object node are retained as `_internal.orphan_relationships`.
- CFB payloads nested in native OLE objects are parsed recursively with depth, byte-size and SHA-256 cycle/duplicate guards. The default depth is one nested container. Parent IDs are attached to nested object records.

These readers increase coverage of public structures, but cannot guarantee semantic decoding of every vendor-private storage, undocumented ActiveX persistence version, malformed Escher stream, or arbitrary package embedded in a workbook. The lossless raw representation is the fallback contract.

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
