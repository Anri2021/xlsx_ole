from __future__ import annotations

import zipfile

import pytest

from xlsxopc import XlsxPackageError, read_xlsx_manifest, read_xlsx_object_blobs


REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def _package(path):
    root_rels = f"""<Relationships xmlns="{REL_NS}">
      <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="/xl/workbook.xml"/>
    </Relationships>"""
    workbook = f"""<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="{R_NS}">
      <sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets>
    </workbook>"""
    workbook_rels = f"""<Relationships xmlns="{REL_NS}">
      <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="/xl/worksheets/sheet1.xml"/>
    </Relationships>"""
    sheet = f"""<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
        xmlns:r="{R_NS}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
        xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing">
      <sheetData/>
      <oleObjects>
        <oleObject progId="Package" shapeId="1025" r:id="rId1">
          <x14:objectPr r:id="rId2">
            <xdr:anchor>
              <xdr:from><xdr:col>2</xdr:col><xdr:colOff>10</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>20</xdr:rowOff></xdr:from>
              <xdr:to><xdr:col>3</xdr:col><xdr:colOff>30</xdr:colOff><xdr:row>5</xdr:row><xdr:rowOff>50</xdr:rowOff></xdr:to>
            </xdr:anchor>
          </x14:objectPr>
        </oleObject>
        <oleObject progId="Unknown.Package" shapeId="1026" r:id="rId4"/>
        <oleObject progId="External.Link" r:id="rId3"/>
      </oleObjects>
      <legacyDrawing r:id="rId5"/>
    </worksheet>"""
    sheet_rels = f"""<Relationships xmlns="{REL_NS}">
      <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject" Target="/xl/embeddings/oleObject1.bin"/>
      <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/>
      <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject" Target="https://example.invalid/linked.bin" TargetMode="External"/>
      <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject" Target="../embeddings/oleObject2.bin"/>
      <Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing" Target="../drawings/vmlDrawing1.vml"/>
    </Relationships>"""
    vml = """<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:x="urn:schemas-microsoft-com:office:excel">
      <v:shape id="_x0000_s1026"><x:ClientData ObjectType="Pict"><x:Row>4</x:Row><x:Column>5</x:Column></x:ClientData></v:shape>
    </xml>"""
    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as package:
        package.writestr("_rels/.rels", root_rels)
        package.writestr("xl/workbook.xml", workbook)
        package.writestr("xl/_rels/workbook.xml.rels", workbook_rels)
        package.writestr("xl/worksheets/sheet1.xml", sheet)
        package.writestr("xl/worksheets/_rels/sheet1.xml.rels", sheet_rels)
        package.writestr("xl/embeddings/oleObject1.bin", b"%PDF-1.7 embedded one")
        package.writestr("xl/embeddings/oleObject2.bin", b"unknown embedded two")
        package.writestr("xl/media/image1.png", b"PNG icon bytes")
        package.writestr("xl/drawings/vmlDrawing1.vml", vml)


def test_manifest_resolves_absolute_targets_and_x14_cell_anchor(tmp_path):
    path = tmp_path / "objects.xlsx"
    _package(path)
    manifest = read_xlsx_manifest(path)
    assert len(manifest.sheets) == 1
    assert manifest.sheets[0].part_name == "xl/worksheets/sheet1.xml"
    first = manifest.objects[0]
    assert first.embedding_part == "xl/embeddings/oleObject1.bin"
    assert first.icon_part == "xl/media/image1.png"
    assert (first.row, first.column) == (2, 3)
    assert (first.row_offset, first.column_offset) == (20, 10)
    assert (first.end_row, first.end_column) == (6, 4)
    assert (first.end_row_offset, first.end_column_offset) == (50, 30)


def test_manifest_uses_legacy_vml_anchor_and_keeps_external_object(tmp_path):
    path = tmp_path / "objects.xlsx"
    _package(path)
    manifest = read_xlsx_manifest(path)
    second, external = manifest.objects[1:]
    assert (second.row, second.column) == (5, 6)
    assert second.embedding_part == "xl/embeddings/oleObject2.bin"
    assert external.is_external is True
    assert external.external_target == "https://example.invalid/linked.bin"
    assert manifest.external_object_count == 1


def test_object_blob_reader_returns_original_target_parts_only(tmp_path):
    path = tmp_path / "objects.xlsx"
    _package(path)
    manifest = read_xlsx_manifest(path)
    assert manifest.objects[0].raw_blob == b"%PDF-1.7 embedded one"
    blobs = {item.target_part: item.raw_blob for item in read_xlsx_object_blobs(path)}
    assert blobs["xl/embeddings/oleObject1.bin"] == b"%PDF-1.7 embedded one"
    assert blobs["xl/embeddings/oleObject2.bin"] == b"unknown embedded two"
    assert blobs["xl/media/image1.png"] == b"PNG icon bytes"
    assert all("linked.bin" not in name for name in blobs)


def test_manifest_and_object_blob_reader_enforce_blob_limits(tmp_path):
    path = tmp_path / "objects-limited.xlsx"
    _package(path)
    manifest = read_xlsx_manifest(path, max_blob_size=5)
    first = manifest.objects[0]
    assert first.raw_blob is None
    assert "configured size limit" in first.read_error
    assert read_xlsx_object_blobs(path, max_object_size=5) == ()

def test_manifest_rejects_noncanonical_zip_member_paths(tmp_path):
    path = tmp_path / "traversal.xlsx"
    _package(path)
    with zipfile.ZipFile(path, "a") as package:
        package.writestr("../outside.txt", b"not allowed")
    with pytest.raises(Exception, match="non-canonical OPC ZIP member"):
        read_xlsx_manifest(path)


def test_manifest_rejects_oversized_xml_parts_before_parsing(tmp_path):
    path = tmp_path / "large-xml.xlsx"
    _package(path)
    with pytest.raises(Exception, match="configured size limit"):
        read_xlsx_manifest(path, max_xml_size=8)


def test_manifest_rejects_duplicate_relationship_ids(tmp_path):
    path = tmp_path / "duplicate-relationship.xlsx"
    _package(path)
    with zipfile.ZipFile(path, "r") as source:
        entries = {name: source.read(name) for name in source.namelist()}
    name = "xl/worksheets/_rels/sheet1.xml.rels"
    xml = entries[name].decode("utf-8")
    duplicate = (
        f'<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/'
        f'officeDocument/2006/relationships/oleObject" Target="../embeddings/duplicate.bin"/>'
    )
    xml = xml.replace("</Relationships>", duplicate + "</Relationships>")
    entries[name] = xml.encode("utf-8")
    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as target:
        for member, data in entries.items():
            target.writestr(member, data)
    with pytest.raises(XlsxPackageError, match="duplicate relationship Id"):
        read_xlsx_manifest(path)
