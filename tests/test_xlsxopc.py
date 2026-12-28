from __future__ import annotations

import hashlib
import zipfile

import pytest

from xlsxopc import (
    XlsxCatalogError,
    XlsxPackageError,
    read_xlsx_manifest, read_xlsx_object_blobs, read_xlsx_objects, read_xlsx_sheets,
)
from xlsxopc.package_catalog import iter_xlsx_cells, iter_xlsx_structures


REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"


def _workbook(path):
    entries = {
        "[Content_Types].xml": f"""<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
          <Default Extension="bin" ContentType="application/octet-stream"/>
          <Default Extension="png" ContentType="image/png"/>
          <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
          <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
          <Override PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>
        </Types>""".encode(),
        "_rels/.rels": f"""<Relationships xmlns="{REL_NS}">
          <Relationship Id="rRoot" Type="{R_NS}/officeDocument" Target="xl/workbook.xml"/>
        </Relationships>""".encode(),
        "xl/workbook.xml": f"""<workbook xmlns="{MAIN_NS}" xmlns:r="{R_NS}">
          <sheets>
            <sheet name="Visible" sheetId="7" r:id="rSheet"/>
            <sheet name="Hidden" sheetId="8" state="veryHidden" r:id="rChart"/>
          </sheets>
        </workbook>""".encode(),
        "xl/_rels/workbook.xml.rels": f"""<Relationships xmlns="{REL_NS}">
          <Relationship Id="rSheet" Type="{R_NS}/worksheet" Target="worksheets/sheet1.xml"/>
          <Relationship Id="rChart" Type="{R_NS}/chartsheet" Target="chartsheets/sheet2.xml"/>
        </Relationships>""".encode(),
        "xl/worksheets/sheet1.xml": f"""<worksheet xmlns="{MAIN_NS}" xmlns:r="{R_NS}">
          <oleObjects><oleObject progId="Package" shapeId="1025" r:id="rOle"/></oleObjects>
        </worksheet>""".encode(),
        "xl/worksheets/_rels/sheet1.xml.rels": f"""<Relationships xmlns="{REL_NS}">
          <Relationship Id="rOle" Type="{R_NS}/oleObject" Target="../embeddings/object.bin"/>
          <Relationship Id="rImage" Type="{R_NS}/image" Target="../media/image.png"/>
          <Relationship Id="rChart" Type="{R_NS}/chart" Target="../charts/chart1.xml"/>
          <Relationship Id="rExternal" Type="{R_NS}/oleObject" Target="https://example.invalid/object" TargetMode="External"/>
          <Relationship Id="rUnknown" Type="https://vendor.example/relationships/customThing" Target="../custom/vendor.bin"/>
        </Relationships>""".encode(),
        "xl/embeddings/object.bin": b"opaque-original-object\x00\xff",
        "xl/media/image.png": b"image-bytes",
        "xl/charts/chart1.xml": b"<chart/>",
        "xl/custom/vendor.bin": b"unknown-package-part",
        "xl/chartsheets/sheet2.xml": b"<chartsheet/>",
    }
    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as package:
        for name, data in entries.items():
            package.writestr(name, data)
    return entries


def test_sheet_catalog_includes_chart_and_visibility_metadata(tmp_path):
    path = tmp_path / "catalog.xlsx"
    _workbook(path)
    sheets = read_xlsx_sheets(path)
    assert len(sheets) == 2
    assert (sheets[0].name, sheets[0].sheet_id, sheets[0].state) == ("Visible", "7", "visible")
    assert sheets[1].relationship_type.endswith("/chartsheet")
    assert sheets[1].state == "veryHidden"
    assert sheets[1].part_name == "xl/chartsheets/sheet2.xml"


def test_object_catalog_uses_full_relationship_uri_and_content_type(tmp_path):
    path = tmp_path / "objects.xlsx"
    _workbook(path)
    objects = read_xlsx_objects(path)
    by_id = {item.relationship_id: item for item in objects}
    assert by_id["rOle"].relationship_type.endswith("/oleObject")
    assert by_id["rOle"].object_kind == "ole_object"
    assert by_id["rOle"].target_part == "xl/embeddings/object.bin"
    assert by_id["rOle"].content_type == "application/octet-stream"
    assert by_id["rOle"].program_id == "Package"
    assert by_id["rImage"].object_kind == "image"
    assert by_id["rChart"].object_kind == "chart"
    assert by_id["rUnknown"].object_kind == "unknown"
    assert by_id["rExternal"].is_external is True
    assert by_id["rExternal"].object_kind == "external_reference"
    assert by_id["rExternal"].external_target == "https://example.invalid/object"


def test_object_blob_is_original_and_hash_matches(tmp_path):
    path = tmp_path / "objects.xlsx"
    entries = _workbook(path)
    blobs = read_xlsx_object_blobs(path)
    blob = next(item for item in blobs if item.target_part == "xl/embeddings/object.bin")
    assert blob.raw_blob == entries["xl/embeddings/object.bin"]
    assert all(item.target_part != "xl/worksheets/sheet1.xml" for item in blobs)
    assert blob.sha256 == hashlib.sha256(blob.raw_blob).hexdigest()
    assert blob.size_bytes == len(blob.raw_blob)
    assert all(item.target_part != "xl/worksheets/sheet1.xml" for item in blobs)
    assert all(item.target_part != "https://example.invalid/object" for item in blobs)
    assert read_xlsx_object_blobs(path, max_object_size=1) == ()



def test_manifest_classification_uses_relationship_not_prog_id(tmp_path):
    path = tmp_path / "manifest.xlsx"
    _workbook(path)
    manifest = read_xlsx_manifest(path)
    item = manifest.objects[0]
    assert item.program_id == "Package"
    assert item.object_kind == "ole_object"


def test_object_catalog_size_limit_preserves_metadata_without_hashing_payload(tmp_path):
    path = tmp_path / "objects-limited.xlsx"
    entries = _workbook(path)
    records = read_xlsx_objects(path, max_object_size=4)
    item = next(record for record in records if record.relationship_id == "rOle")
    assert item.target_part == "xl/embeddings/object.bin"
    assert item.size_bytes == len(entries["xl/embeddings/object.bin"])
    assert item.sha256 is None
    assert item.read_status == "skipped_size_limit"
    assert "max_object_size" in item.read_error
    assert read_xlsx_object_blobs(path, max_object_size=4) == ()


def _large_worksheet(path, rows: int = 4_000):
    entries = _workbook(path)
    row_parts = [
        (
            f'<row r="{index}">'
            f'<c r="A{index}" t="n"><v>{index}</v></c>'
            f'<c r="B{index}" t="inlineStr"><is><t>row-{index}</t></is></c>'
            '</row>'
        )
        for index in range(1, rows + 1)
    ]
    sheet = entries["xl/worksheets/sheet1.xml"]
    sheet = sheet.replace(
        b"</worksheet>",
        ("<sheetData>" + "".join(row_parts) + "</sheetData></worksheet>").encode(),
    )
    entries["xl/worksheets/sheet1.xml"] = sheet
    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as package:
        for name, data in entries.items():
            package.writestr(name, data)
    return entries


def test_large_worksheet_manifest_scans_descriptors_without_metadata_xml_limit(tmp_path):
    path = tmp_path / "large-manifest.xlsx"
    entries = _large_worksheet(path)
    assert len(entries["xl/worksheets/sheet1.xml"]) > 16 * 1024

    manifest = read_xlsx_manifest(
        path,
        max_xml_size=1024,
        max_worksheet_xml_size=2 * 1024 * 1024,
        include_blobs=False,
    )
    assert len(manifest.sheets) == 1
    assert len(manifest.objects) == 1
    ole_object = next(item for item in manifest.objects if item.relationship_id == "rOle")
    assert ole_object.embedding_part == "xl/embeddings/object.bin"


def test_large_worksheet_cells_and_structures_use_separate_size_limit(tmp_path):
    path = tmp_path / "large-catalog.xlsx"
    entries = _large_worksheet(path)
    manifest = read_xlsx_manifest(
        path,
        max_xml_size=1024,
        max_worksheet_xml_size=2 * 1024 * 1024,
        include_blobs=False,
    )

    cells = list(iter_xlsx_cells(
        path,
        manifest.sheets,
        max_xml_size=1024,
        max_worksheet_xml_size=2 * 1024 * 1024,
    ))
    assert len(cells) == 8_000
    assert cells[0].cell_ref == "A1"
    assert cells[-1].cell_ref == "B4000"

    structures = list(iter_xlsx_structures(
        path,
        max_xml_size=1024,
        max_worksheet_xml_size=2 * 1024 * 1024,
        max_elements=20_000,
        max_total_elements=30_000,
    ))
    assert any(
        record.source_part == "xl/worksheets/sheet1.xml"
        and record.element_name == "sheetData"
        for record in structures
    )
    assert not any(
        record.source_part == "xl/worksheets/sheet1.xml"
        and record.element_name == "xml_part_skipped_size_limit"
        for record in structures
    )


def test_large_worksheet_limit_is_enforced_separately(tmp_path):
    path = tmp_path / "large-limit.xlsx"
    _large_worksheet(path)

    with pytest.raises(XlsxPackageError, match="max_worksheet_xml_size"):
        read_xlsx_manifest(
            path,
            max_xml_size=1024,
            max_worksheet_xml_size=1024,
            include_blobs=False,
        )

    manifest = read_xlsx_manifest(
        path,
        max_xml_size=1024,
        max_worksheet_xml_size=2 * 1024 * 1024,
        include_blobs=False,
    )
    with pytest.raises(ValueError, match="max_worksheet_xml_size"):
        list(iter_xlsx_cells(
            path,
            manifest.sheets,
            max_xml_size=1024,
            max_worksheet_xml_size=1024,
        ))


def _shared_string_xlsx(path, shared_strings: list[str]) -> None:
    values = "".join(
        f"<si><r><t>{value}</t></r></si>" for value in shared_strings
    )
    cells = "".join(
        f'<c r="{chr(65 + index)}1" t="s"><v>{index}</v></c>'
        for index in range(len(shared_strings))
    )
    entries = {
        "[Content_Types].xml": f"""<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
          <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
          <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
          <Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>
        </Types>""".encode(),
        "_rels/.rels": f"""<Relationships xmlns="{REL_NS}">
          <Relationship Id="rRoot" Type="{R_NS}/officeDocument" Target="xl/workbook.xml"/>
        </Relationships>""".encode(),
        "xl/workbook.xml": f"""<workbook xmlns="{MAIN_NS}" xmlns:r="{R_NS}">
          <sheets><sheet name="Data" sheetId="1" r:id="rSheet"/></sheets>
        </workbook>""".encode(),
        "xl/_rels/workbook.xml.rels": f"""<Relationships xmlns="{REL_NS}">
          <Relationship Id="rSheet" Type="{R_NS}/worksheet" Target="worksheets/sheet1.xml"/>
          <Relationship Id="rStrings" Type="{R_NS}/sharedStrings" Target="sharedStrings.xml"/>
        </Relationships>""".encode(),
        "xl/worksheets/sheet1.xml": f"""<worksheet xmlns="{MAIN_NS}">
          <sheetData><row r="1">{cells}</row></sheetData>
        </worksheet>""".encode(),
        "xl/sharedStrings.xml": (
            f'<sst xmlns="{MAIN_NS}" count="{len(shared_strings)}" uniqueCount="{len(shared_strings)}">'
            + values + "</sst>"
        ).encode(),
    }
    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as archive:
        for name, payload in entries.items():
            archive.writestr(name, payload)


def test_large_shared_strings_use_temporary_disk_index_and_release_it(tmp_path, monkeypatch):
    from pathlib import Path
    import xlsxopc.package_catalog as package_catalog

    path = tmp_path / "large-shared-strings.xlsx"
    values = ["alpha-" + ("a" * 2_000), "beta-" + ("b" * 2_000)]
    _shared_string_xlsx(path, values)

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
    records = list(package_catalog.iter_xlsx_cells(
        path,
        max_xml_size=2_048,
        max_shared_strings_size=12_000,
    ))

    assert [item.value_text for item in records] == values
    assert len(created) == 1
    assert not Path(created[0].name).exists()


def test_large_shared_strings_have_an_independent_size_limit(tmp_path):
    path = tmp_path / "shared-strings-limit.xlsx"
    _shared_string_xlsx(path, ["large-" + ("x" * 4_000)])

    # The shared-string part is larger than max_xml_size, but it is accepted
    # under its own cap; small workbook and relationship XML remain bounded.
    cells = list(iter_xlsx_cells(
        path,
        max_xml_size=2_048,
        max_shared_strings_size=8_192,
    ))
    assert cells[0].value_text == "large-" + ("x" * 4_000)

    with pytest.raises(XlsxCatalogError, match="max_shared_strings_size"):
        list(iter_xlsx_cells(
            path,
            max_xml_size=8_192,
            max_shared_strings_size=2_048,
        ))


def test_shared_string_lookup_cleanup_when_cell_iteration_is_closed_early(tmp_path, monkeypatch):
    from pathlib import Path
    import xlsxopc.package_catalog as package_catalog

    path = tmp_path / "shared-strings-early-close.xlsx"
    _shared_string_xlsx(path, ["alpha-" + ("a" * 2_000), "beta-" + ("b" * 2_000)])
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
    records = package_catalog.iter_xlsx_cells(
        path,
        max_xml_size=2_048,
        max_shared_strings_size=12_000,
    )
    assert next(records).value_text.startswith("alpha-")
    assert created and Path(created[0].name).is_dir()
    records.close()
    assert not Path(created[0].name).exists()


def test_shared_strings_use_separate_xml_structure_catalog_limit(tmp_path):
    path = tmp_path / "shared-strings-structures.xlsx"
    _shared_string_xlsx(path, ["large-" + ("x" * 4_000)])

    records = list(iter_xlsx_structures(
        path,
        max_xml_size=2_048,
        max_shared_strings_size=8_192,
    ))
    assert any(
        item.source_part == "xl/sharedStrings.xml"
        and item.element_name == "sst"
        for item in records
    )
    assert not any(
        item.source_part == "xl/sharedStrings.xml"
        and item.element_name == "xml_part_skipped_size_limit"
        for item in records
    )

    limited = list(iter_xlsx_structures(
        path,
        max_xml_size=8_192,
        max_shared_strings_size=1_024,
    ))
    skipped = next(
        item for item in limited
        if item.source_part == "xl/sharedStrings.xml"
        and item.element_name == "xml_part_skipped_size_limit"
    )
    assert "max_shared_strings_size" in skipped.attributes


def test_large_workbook_benchmark_can_generate_disk_backed_shared_strings(tmp_path, monkeypatch):
    import xlsxopc.package_catalog as package_catalog
    from benchmarks.benchmark_large_xlsx import write_synthetic_xlsx

    monkeypatch.setattr(package_catalog, "_SHARED_STRINGS_MEMORY_THRESHOLD", 64)
    path = tmp_path / "benchmark-shared-strings.xlsx"
    write_synthetic_xlsx(path, rows=5, shared_strings=True)

    cells = list(iter_xlsx_cells(
        path,
        max_xml_size=2_048,
        max_shared_strings_size=8_192,
    ))
    assert [item.value_text for item in cells if item.cell_type == "s"] == [
        "row-1", "row-2", "row-3", "row-4", "row-5"
    ]
