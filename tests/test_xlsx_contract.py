from __future__ import annotations
import sys
import sqlite3
import json
import zipfile
from pathlib import Path

import pytest

from xlsxcontract import (
    CatalogSink, EmbeddedObjectRecord, InventoryOptions, PackagePartRecord,
    SourceRecord, write_xlsx_inventory,
)

REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"

def _workbook(path: Path) -> dict[str, bytes]:
    entries = {
        "_rels/.rels": f'''<Relationships xmlns="{REL_NS}">
          <Relationship Id="rRoot" Type="{R_NS}/officeDocument" Target="xl/workbook.xml"/>
        </Relationships>'''.encode(),
        "xl/workbook.xml": f'''<workbook xmlns="{MAIN_NS}" xmlns:r="{R_NS}">
          <sheets><sheet name="Data" sheetId="1" r:id="rSheet"/></sheets>
        </workbook>'''.encode(),
        "xl/_rels/workbook.xml.rels": f'''<Relationships xmlns="{REL_NS}">
          <Relationship Id="rSheet" Type="{R_NS}/worksheet" Target="worksheets/sheet1.xml"/>
        </Relationships>'''.encode(),
        "xl/worksheets/sheet1.xml": f'''<worksheet xmlns="{MAIN_NS}" xmlns:r="{R_NS}">
          <sheetData><row r="1"><c r="A1"><v>17</v></c></row></sheetData>
          <oleObjects><oleObject progId="Package" shapeId="1025" r:id="rOle"/>
          <oleObject progId="Link" r:id="rExternal"/></oleObjects>
        </worksheet>'''.encode(),
        "xl/worksheets/_rels/sheet1.xml.rels": f'''<Relationships xmlns="{REL_NS}">
          <Relationship Id="rOle" Type="{R_NS}/oleObject" Target="../embeddings/object.bin"/>
          <Relationship Id="rExternal" Type="{R_NS}/oleObject" Target="https://example.test/object" TargetMode="External"/>
          <Relationship Id="rUnknown" Type="https://vendor.example/relationships/customPart" Target="../../custom/vendor.bin"/>
        </Relationships>'''.encode(),
        "xl/embeddings/object.bin": b"opaque embedded bytes\\x00\\xff",
        "custom/vendor.bin": b"opaque vendor bytes",
    }
    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as archive:
        for name, data in entries.items():
            archive.writestr(name, data)
    return entries

class MemorySink:
    def __init__(self, fail_after: int | None = None):
        self.source = None
        self.records = []
        self.committed = False
        self.rolled_back = False
        self.fail_after = fail_after

    def begin(self, source: SourceRecord) -> None:
        self.source = source

    def write(self, record) -> None:
        if self.fail_after is not None and len(self.records) >= self.fail_after:
            raise RuntimeError("simulated database write failure")
        self.records.append(record)

    def commit(self) -> None:
        self.committed = True

    def rollback(self) -> None:
        self.rolled_back = True
        self.records.clear()
        self.source = None

def test_database_neutral_inventory_preserves_parts_and_emits_references(tmp_path):
    path = tmp_path / "contract.xlsx"
    entries = _workbook(path)
    sink = MemorySink()

    report = write_xlsx_inventory(path, sink)

    assert report.complete is True
    assert sink.committed and not sink.rolled_back
    assert sink.source.file_name == "contract.xlsx"
    assert sink.source.raw_blob == path.read_bytes()
    assert sink.source.sha256 == report.source_sha256
    package_parts = {r.part_name: r for r in sink.records if isinstance(r, PackagePartRecord)}
    assert package_parts["xl/embeddings/object.bin"].raw_blob == entries["xl/embeddings/object.bin"]
    embedded = [r for r in sink.records if isinstance(r, EmbeddedObjectRecord)]
    internal = next(r for r in embedded if r.relationship_id == "rOle")
    external = next(r for r in embedded if r.relationship_id == "rExternal")
    unknown = next(r for r in embedded if r.relationship_id == "rUnknown")
    assert internal.target_part == "xl/embeddings/object.bin"
    assert internal.sha256 == package_parts[internal.target_part].sha256
    assert not hasattr(internal, "raw_blob")
    assert external.is_external and external.target_part is None
    assert external.external_target == "https://example.test/object"
    assert unknown.object_kind == "unknown"
    assert any(getattr(r, "code", None) == "unknown_object_kind" for r in sink.records)


def test_inventory_can_hash_package_parts_without_retaining_decompressed_blobs(tmp_path):
    path = tmp_path / "no-part-blobs.xlsx"
    entries = _workbook(path)
    sink = MemorySink()

    report = write_xlsx_inventory(
        path,
        sink,
        options=InventoryOptions(include_package_part_blobs=False),
    )

    assert report.complete is True
    part = next(
        record for record in sink.records
        if isinstance(record, PackagePartRecord)
        and record.part_name == "xl/embeddings/object.bin"
    )
    import hashlib
    assert part.raw_blob is None
    assert part.read_status == "read"
    assert part.sha256 == hashlib.sha256(entries["xl/embeddings/object.bin"]).hexdigest()

def test_part_size_limit_is_explicit_and_makes_report_incomplete(tmp_path):
    path = tmp_path / "limited.xlsx"
    _workbook(path)
    sink = MemorySink()

    report = write_xlsx_inventory(path, sink, options=InventoryOptions(max_part_size=4))

    part = next(r for r in sink.records if isinstance(r, PackagePartRecord) and r.part_name == "xl/embeddings/object.bin")
    assert part.raw_blob is None
    assert part.read_status == "skipped_size_limit"
    assert report.complete is False
    assert "one_or_more_package_parts_not_materialized" in report.incomplete_reasons

def test_sink_failure_rolls_back_and_propagates(tmp_path):
    path = tmp_path / "rollback.xlsx"
    _workbook(path)
    sink = MemorySink(fail_after=2)

    with pytest.raises(RuntimeError, match="simulated database write failure"):
        write_xlsx_inventory(path, sink)

    assert sink.rolled_back is True
    assert sink.committed is False
    assert sink.source is None
    assert sink.records == []

def test_contract_package_does_not_import_database_or_ole_packages():
    import subprocess

    result = subprocess.run(
        [sys.executable, "-c",
         "import sys, xlsxcontract; "
         "assert not any(n == \"duckdb\" or n.startswith(\"duckdb.\") for n in sys.modules); "
         "assert not any(n == \"olecore\" or n.startswith(\"olecore.\") for n in sys.modules); "
         "assert not any(n == \"xlsxduckdb\" or n.startswith(\"xlsxduckdb.\") for n in sys.modules)"],
        capture_output=True, text=True, check=False,
    )
    assert result.returncode == 0, result.stderr

def test_contract_protocol_is_runtime_checkable():
    sink = MemorySink()
    assert isinstance(sink, CatalogSink)


def test_sqlite_reference_sink_persists_contract_records_without_duplicate_object_blob(tmp_path):
    from examples.sqlite_contract_sink import SQLiteCatalogSink

    path = tmp_path / "sqlite-contract.xlsx"
    entries = _workbook(path)
    database = tmp_path / "catalog.sqlite"
    with sqlite3.connect(database) as connection:
        sink = SQLiteCatalogSink(connection)
        report = write_xlsx_inventory(path, sink)
        assert report.complete is True
        source = connection.execute(
            "SELECT contract_version, file_name, sha256, raw_blob FROM sources"
        ).fetchone()
        assert source[0] == "1.0"
        assert source[1] == "sqlite-contract.xlsx"
        assert source[2] == report.source_sha256
        assert source[3] == path.read_bytes()
        part = connection.execute(
            "SELECT raw_blob FROM package_parts WHERE part_name='xl/embeddings/object.bin'"
        ).fetchone()[0]
        assert part == entries["xl/embeddings/object.bin"]
        object_json = connection.execute(
            "SELECT payload_json FROM catalog_records "
            "WHERE record_type='EmbeddedObjectRecord'"
        ).fetchone()[0]
        object_record = json.loads(object_json)
        assert object_record["target_part"] == "xl/embeddings/object.bin"
        assert "raw_blob" not in object_record
        assert connection.execute(
            "SELECT count(*) FROM catalog_records WHERE record_type='DiagnosticRecord'"
        ).fetchone()[0] >= 1


def _append_large_worksheet_rows(path: Path, rows: int = 3_000) -> None:
    entries = _workbook(path)
    worksheet = entries["xl/worksheets/sheet1.xml"]
    extra_rows = "".join(
        f'<row r="{index}"><c r="A{index}"><v>{index}</v></c></row>'
        for index in range(2, rows + 2)
    ).encode()
    entries["xl/worksheets/sheet1.xml"] = worksheet.replace(
        b"</sheetData>", extra_rows + b"</sheetData>"
    )
    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as archive:
        for name, payload in entries.items():
            archive.writestr(name, payload)


def test_inventory_streams_large_worksheet_with_separate_xml_size_limit(tmp_path):
    path = tmp_path / "large-inventory.xlsx"
    _append_large_worksheet_rows(path)
    sink = MemorySink()

    report = write_xlsx_inventory(
        path,
        sink,
        options=InventoryOptions(
            max_xml_size=1024,
            max_worksheet_xml_size=2 * 1024 * 1024,
        ),
    )

    assert report.complete is True
    assert report.cell_count == 3_001
    assert report.embedded_object_count == 3
    assert sink.committed


def test_inventory_rejects_worksheet_over_explicit_worksheet_limit_before_begin(tmp_path):
    path = tmp_path / "large-inventory-limited.xlsx"
    _append_large_worksheet_rows(path)
    sink = MemorySink()

    with pytest.raises(ValueError, match="max_worksheet_xml_size"):
        write_xlsx_inventory(
            path,
            sink,
            options=InventoryOptions(
                max_xml_size=1024,
                max_worksheet_xml_size=1024,
            ),
        )
    assert sink.source is None
    assert not sink.committed
    assert not sink.rolled_back


def _workbook_with_shared_strings(path: Path, *, text_size: int = 4_000) -> None:
    entries = _workbook(path)
    workbook_rels = entries["xl/_rels/workbook.xml.rels"]
    entries["xl/_rels/workbook.xml.rels"] = workbook_rels.replace(
        b"</Relationships>",
        f'<Relationship Id="rStrings" Type="{R_NS}/sharedStrings" Target="sharedStrings.xml"/></Relationships>'.encode(),
    )
    sheet = entries["xl/worksheets/sheet1.xml"]
    entries["xl/worksheets/sheet1.xml"] = sheet.replace(
        b'<c r="A1"><v>17</v></c>',
        b'<c r="A1" t="s"><v>0</v></c>',
    )
    value = "shared-" + ("x" * text_size)
    entries["xl/sharedStrings.xml"] = (
        f'<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        f'<si><r><t>{value}</t></r></si></sst>'
    ).encode()
    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as archive:
        for name, payload in entries.items():
            archive.writestr(name, payload)


def test_inventory_uses_separate_shared_string_limit_and_interprets_string(tmp_path):
    path = tmp_path / "shared-strings-contract.xlsx"
    _workbook_with_shared_strings(path)
    sink = MemorySink()

    report = write_xlsx_inventory(
        path,
        sink,
        options=InventoryOptions(
            max_xml_size=1_024,
            max_shared_strings_size=8_192,
            include_package_part_blobs=False,
        ),
    )

    assert report.complete
    cell = next(record for record in sink.records if getattr(record, "cell_reference", None) == "A1")
    assert cell.value_text == "shared-" + ("x" * 4_000)


def test_inventory_rejects_shared_strings_over_limit_before_opening_sink(tmp_path):
    path = tmp_path / "shared-strings-contract-limited.xlsx"
    _workbook_with_shared_strings(path)
    sink = MemorySink()

    with pytest.raises(ValueError, match="max_shared_strings_size"):
        write_xlsx_inventory(
            path,
            sink,
            options=InventoryOptions(
                max_xml_size=8_192,
                max_shared_strings_size=1_024,
                include_package_part_blobs=False,
            ),
        )

    assert sink.source is None
    assert sink.records == []
    assert not sink.committed
    assert not sink.rolled_back


def test_inventory_closes_disk_backed_shared_strings_when_sink_begin_fails(tmp_path, monkeypatch):
    from pathlib import Path
    import xlsxopc.package_catalog as package_catalog

    path = tmp_path / "shared-strings-sink-failure.xlsx"
    _workbook_with_shared_strings(path)
    monkeypatch.setattr(package_catalog, "_SHARED_STRINGS_MEMORY_THRESHOLD", 64)

    real_temporary_directory = package_catalog.tempfile.TemporaryDirectory
    created = []

    def tracking_temporary_directory(*args, **kwargs):
        directory = real_temporary_directory(*args, **kwargs)
        created.append(directory)
        return directory

    monkeypatch.setattr(
        package_catalog.tempfile, "TemporaryDirectory", tracking_temporary_directory
    )

    class FailingSink:
        def __init__(self):
            self.rolled_back = False

        def begin(self, source):
            raise RuntimeError("destination unavailable")

        def write(self, record):
            raise AssertionError("writes must not occur")

        def commit(self):
            raise AssertionError("commit must not occur")

        def rollback(self):
            self.rolled_back = True

    sink = FailingSink()
    with pytest.raises(RuntimeError, match="destination unavailable"):
        write_xlsx_inventory(
            path,
            sink,
            options=InventoryOptions(
                max_shared_strings_size=8_192,
                include_package_part_blobs=False,
            ),
        )

    assert sink.rolled_back
    assert created
    assert not Path(created[0].name).exists()
