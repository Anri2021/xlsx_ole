from __future__ import annotations

import io
import sys
import types
from datetime import datetime

from olecore.document_formats import (
    _detect_document_format,
    parse_biff_xls,
    parse_document,
    parse_msg,
    parse_msi,
    parse_vba,
)


def test_msg_extracts_properties_body_and_attachment_bytes(monkeypatch):
    attachment = types.SimpleNamespace(
        longFilename="report.pdf",
        shortFilename="REPORT.PDF",
        name="reported.pdf",
        data=b"%PDF-1.7 original attachment",
        mimetype="application/pdf",
        contentId="<attachment-1>",
        hidden=False,
        type="data",
    )

    class FakeMessage:
        subject = "Quarterly report"
        sender = "sender@example.test"
        to = "recipient@example.test"
        cc = None
        bcc = None
        date = datetime(2026, 1, 2, 3, 4, 5)
        receivedTime = None
        messageId = "<message-1>"
        inReplyTo = None
        importanceString = "Normal"
        classType = "IPM.Note"
        isRead = True
        isSent = False
        body = "Hello"
        htmlBody = b"<p>Hello</p>"
        rtfBody = None
        attachments = [attachment]
        closed = False

        def close(self):
            self.closed = True

    message = FakeMessage()
    module = types.ModuleType("extract_msg")
    module.openMsg = lambda data, **kwargs: message
    monkeypatch.setitem(sys.modules, "extract_msg", module)

    raw = b"original msg bytes"
    result = parse_msg(raw)
    assert result.status == "decoded"
    assert result.raw_blob == raw
    assert result.metadata["subject"] == "Quarterly report"
    assert result.metadata["sender"] == "sender@example.test"
    assert result.records[0].kind == "body_text"
    extracted = next(record for record in result.records if record.kind == "attachment")
    assert extracted.name == "report.pdf"
    assert extracted.raw_blob == b"%PDF-1.7 original attachment"
    assert extracted.payload_blob == extracted.raw_blob
    assert extracted.fields["mimetype"] == "application/pdf"
    assert message.closed is True


def test_msg_handles_embedded_message_attachments(monkeypatch):
    embedded = types.SimpleNamespace(subject="Attached message", attachments=[])
    attachment = types.SimpleNamespace(
        longFilename="forwarded.msg", shortFilename=None, name=None,
        data=embedded, mimetype="application/vnd.ms-outlook",
    )
    message = types.SimpleNamespace(
        attachments=[attachment],
        close=lambda: None,
    )
    module = types.ModuleType("extract_msg")
    module.openMsg = lambda data, **kwargs: message
    monkeypatch.setitem(sys.modules, "extract_msg", module)

    result = parse_msg(b"msg", include_body=False)
    record = result.records[0]
    assert record.fields["embedded_message"] is True
    assert record.fields["embedded_message_subject"] == "Attached message"
    assert record.payload_blob is None


def test_biff_decoder_maps_cell_types_and_reports_truncation(monkeypatch):
    class Cell:
        def __init__(self, value, ctype):
            self.value, self.ctype = value, ctype

    class Sheet:
        name = "Data"
        nrows = 2
        ncols = 2
        visibility = 0
        cells = [
            [Cell("Name", 1), Cell("Count", 1)],
            [Cell("Alpha", 1), Cell(42.0, 2)],
        ]

        def cell(self, row, column):
            return self.cells[row][column]

    class Book:
        biff_version = 80
        encoding = "utf_16_le"
        datemode = 0
        nsheets = 1
        name_obj_list = []
        released = False

        def sheet_names(self):
            return ["Data"]

        def sheet_by_index(self, index):
            return Sheet()

        def release_resources(self):
            self.released = True

    book = Book()
    xlrd = types.ModuleType("xlrd")
    xlrd.__version__ = "2.0.1"
    xlrd.XL_CELL_EMPTY = 0
    xlrd.XL_CELL_TEXT = 1
    xlrd.XL_CELL_NUMBER = 2
    xlrd.XL_CELL_DATE = 3
    xlrd.XL_CELL_BOOLEAN = 4
    xlrd.XL_CELL_ERROR = 5
    xlrd.XL_CELL_BLANK = 6
    xlrd.biffh = types.SimpleNamespace(error_text_from_code={7: "#DIV/0!"})
    xlrd.open_workbook = lambda **kwargs: book
    xlrd.xldate_as_datetime = lambda value, datemode: datetime(2020, 1, 1)
    monkeypatch.setitem(sys.modules, "xlrd", xlrd)

    result = parse_biff_xls(b"fake xls", max_rows_per_sheet=1)
    sheet_record = result.records[0]
    assert result.status == "decoded"
    assert sheet_record.name == "Data"
    assert sheet_record.fields["rows"] == [["Name", "Count"]]
    assert sheet_record.fields["truncated"] is True
    assert result.metadata["biff_version"] == 80
    assert book.released is True


def test_vba_parser_extracts_source_and_static_findings(monkeypatch):
    class FakeParser:
        type = "OLE"
        closed = False

        def __init__(self, filename, data):
            self.filename = filename
            self.data = data

        def detect_vba_macros(self):
            return True

        def detect_xlm_macros(self):
            return False

        def extract_macros(self):
            return iter([
                ("book.xls", ["VBA", "Module1"], "Module1", "Sub Hello()\nEnd Sub"),
            ])

        def analyze_macros(self, **kwargs):
            return [("AutoExec", "Auto_Open", "Runs when opened")]

        def close(self):
            self.closed = True

    olevba = types.ModuleType("oletools.olevba")
    olevba.VBA_Parser = FakeParser
    oletools = types.ModuleType("oletools")
    oletools.__path__ = []
    monkeypatch.setitem(sys.modules, "oletools", oletools)
    monkeypatch.setitem(sys.modules, "oletools.olevba", olevba)

    result = parse_vba(b"office file", filename="book.xls")
    assert result.status == "decoded"
    assert result.metadata["contains_vba"] is True
    module = next(record for record in result.records if record.kind == "vba_module")
    assert module.name == "Module1"
    assert module.fields["stream_path"] == "VBA/Module1"
    finding = next(record for record in result.records if record.kind == "vba_finding")
    assert finding.fields["category"] == "AutoExec"


def test_msi_uses_msiinfo_and_preserves_table_and_stream_bytes(monkeypatch):
    import olecore.document_formats as formats

    monkeypatch.setattr(formats.shutil, "which", lambda name: "/usr/bin/msiinfo" if name == "msiinfo" else None)

    def fake_run(args, **kwargs):
        command = args[1]
        if command == "tables":
            stdout = b"Property\nFile\n"
        elif command == "streams":
            stdout = b"Binary.Payload\n"
        elif command == "suminfo":
            stdout = b"Title: Example package\n"
        elif command == "export":
            table = args[3]
            stdout = f"Table: {table}\nColumn\tValue\n".encode()
        elif command == "extract":
            stdout = b"binary stream bytes"
        else:
            raise AssertionError(args)
        return types.SimpleNamespace(returncode=0, stdout=stdout, stderr=b"")

    monkeypatch.setattr(formats.subprocess, "run", fake_run)
    raw = b"original msi package"
    result = parse_msi(
        raw, include_table_exports=True, include_stream_data=True,
        analyze_custom_actions=False,
    )
    assert result.status == "decoded"
    assert result.raw_blob == raw
    assert result.metadata["table_names"] == ["Property", "File"]
    assert next(record for record in result.records if record.kind == "msi_table" and record.name == "File").raw_blob.startswith(b"Table: File")
    stream = next(record for record in result.records if record.kind == "msi_stream")
    assert stream.payload_blob == b"binary stream bytes"


def test_msi_without_installed_backend_is_explicit(monkeypatch):
    import olecore.document_formats as formats

    monkeypatch.setattr(formats.shutil, "which", lambda name: None)
    result = parse_msi(b"msi")
    assert result.status == "unsupported_dependency"
    assert result.raw_blob == b"msi"
    assert "msitools" in result.errors[0]


def test_document_dispatcher_auto_detects_openxml_vba(monkeypatch):
    calls = {}
    import olecore.document_formats as formats

    def fake_parse_vba(data, *, filename=None, **kwargs):
        calls["filename"] = filename
        return formats.DocumentParseResult(
            raw_blob=data, format_id="vba", parser="fake", status="decoded"
        )

    monkeypatch.setattr(formats, "parse_vba", fake_parse_vba)
    buffer = io.BytesIO()
    import zipfile
    with zipfile.ZipFile(buffer, "w") as archive:
        archive.writestr("xl/vbaProject.bin", b"fake")
        archive.writestr("xl/workbook.xml", b"<workbook/>")

    result = parse_document(buffer.getvalue())
    assert result.format_id == "vba"
    assert result.metadata["detection"]["container"] == "openxml"
    assert calls["filename"] is None


def test_unknown_document_stays_opaque():
    result = parse_document(b"not a recognized document")
    assert result.format_id == "unknown"
    assert result.status == "opaque"
    assert result.raw_blob == b"not a recognized document"
