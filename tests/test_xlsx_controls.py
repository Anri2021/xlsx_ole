from __future__ import annotations

import zipfile

import pytest

from xlsxopc import XlsxPackageError, read_xlsx_controls, read_xlsx_manifest


REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def _control_package(path):
    root_rels = f"""<Relationships xmlns="{REL_NS}">
      <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="/xl/workbook.xml"/>
    </Relationships>"""
    workbook = f"""<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="{R_NS}">
      <sheets><sheet name="Controls" sheetId="1" r:id="rId1"/></sheets>
    </workbook>"""
    workbook_rels = f"""<Relationships xmlns="{REL_NS}">
      <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="/xl/worksheets/sheet1.xml"/>
    </Relationships>"""
    sheet = f"""<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="{R_NS}">
      <controls><control shapeId="1025" r:id="rId1" name="Button 1"/></controls>
      <legacyDrawing r:id="rId2"/>
    </worksheet>"""
    sheet_rels = f"""<Relationships xmlns="{REL_NS}">
      <Relationship Id="rId1" Type="http://schemas.microsoft.com/office/2006/relationships/activeXControl" Target="../activeX/activeX1.xml"/>
      <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing" Target="../drawings/vmlDrawing1.vml"/>
      <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject" Target="../embeddings/orphan.bin"/>
    </Relationships>"""
    control_rels = f"""<Relationships xmlns="{REL_NS}">
      <Relationship Id="rId1" Type="http://schemas.microsoft.com/office/2006/relationships/activeXControlBinary" Target="activeX1.bin"/>
      <Relationship Id="rId2" Type="http://schemas.microsoft.com/office/2006/relationships/ctrlProp" Target="../ctrlProps/ctrlProp1.xml"/>
    </Relationships>"""
    vml = """<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:x="urn:schemas-microsoft-com:office:excel">
      <v:shape id="_x0000_s1025"><x:ClientData ObjectType="Button"><x:Row>3</x:Row><x:Column>4</x:Column></x:ClientData></v:shape>
      <v:shape id="_x0000_s1026" alt="Enable feature">
        <x:ClientData ObjectType="Checkbox">
          <x:Row>7</x:Row><x:Column>2</x:Column><x:Checked>1</x:Checked>
          <x:FmlaLink>Sheet1!$A$1</x:FmlaLink>
        </x:ClientData>
      </v:shape>
    </xml>"""
    with zipfile.ZipFile(path, "w") as package:
        package.writestr("_rels/.rels", root_rels)
        package.writestr("xl/workbook.xml", workbook)
        package.writestr("xl/_rels/workbook.xml.rels", workbook_rels)
        package.writestr("xl/worksheets/sheet1.xml", sheet)
        package.writestr("xl/worksheets/_rels/sheet1.xml.rels", sheet_rels)
        package.writestr("xl/activeX/activeX1.xml", '<ax:ocx xmlns:ax="urn:schemas-microsoft-com:office:activex" classid="{ABC}"/>')
        package.writestr("xl/activeX/_rels/activeX1.xml.rels", control_rels)
        package.writestr("xl/activeX/activeX1.bin", b"activex-persistence")
        package.writestr("xl/ctrlProps/ctrlProp1.xml", b"<formControlPr/>")
        package.writestr("xl/drawings/vmlDrawing1.vml", vml)


def test_manifest_reads_activex_and_form_control_parts_without_execution(tmp_path):
    path = tmp_path / "controls.xlsx"
    _control_package(path)

    manifest = read_xlsx_manifest(path)
    control = manifest.controls[0]
    vml_control = manifest.controls[1]

    assert control.name == "Button 1"
    assert control.control_type == "{ABC}"
    assert control.raw_binary == b"activex-persistence"
    assert control.raw_properties == b"<formControlPr/>"
    assert (control.row, control.column) == (4, 5)
    # The VML fallback shape for the ActiveX control is deduplicated.
    assert len(manifest.controls) == 2
    assert vml_control.control_type == "checkbox"
    assert vml_control.name == "Enable feature"
    assert (vml_control.row, vml_control.column) == (8, 3)
    assert vml_control.fields["Checked"] == "1"
    assert vml_control.fields["FmlaLink"] == "Sheet1!$A$1"
    assert manifest.orphan_relationships[0]["relationship_id"] == "rId3"
    assert len(read_xlsx_controls(path)) == 2


def test_manifest_enforces_uncompressed_zip_and_binary_part_limits(tmp_path):
    path = tmp_path / "controls-limited.xlsx"
    _control_package(path)

    with pytest.raises(XlsxPackageError, match="uncompressed size"):
        read_xlsx_manifest(path, max_total_uncompressed=32)

    manifest = read_xlsx_manifest(path, max_blob_size=5)
    control = manifest.controls[0]
    assert control.raw_binary is None
    assert "configured size limit" in control.read_error


def test_manifest_rejects_duplicate_zip_member_names(tmp_path):
    path = tmp_path / "duplicate.xlsx"
    _control_package(path)
    with zipfile.ZipFile(path, "a") as package:
        package.writestr("xl/workbook.xml", "<workbook/>")

    with pytest.raises(XlsxPackageError, match="duplicate OPC ZIP member"):
        read_xlsx_manifest(path)


def test_read_xlsx_controls_exposes_blob_size_limit(tmp_path):
    path = tmp_path / "controls-limited.xlsx"
    _control_package(path)
    control = read_xlsx_controls(path, max_blob_size=5)[0]
    assert control.raw_binary is None
    assert "configured size limit" in control.read_error


def test_metadata_only_manifest_retains_control_metadata_without_duplicate_blobs(tmp_path):
    path = tmp_path / "controls-metadata-only.xlsx"
    _control_package(path)

    manifest = read_xlsx_manifest(path, include_blobs=False)
    control = manifest.controls[0]
    assert control.control_type == "{ABC}"
    assert control.control_part == "xl/activeX/activeX1.xml"
    assert control.binary_part == "xl/activeX/activeX1.bin"
    assert control.properties_part == "xl/ctrlProps/ctrlProp1.xml"
    assert control.raw_control is None
    assert control.raw_binary is None
    assert control.raw_properties is None