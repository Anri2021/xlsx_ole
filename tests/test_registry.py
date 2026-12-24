from __future__ import annotations

import io
import struct
import sys
import types

import pytest

from olecore import (
    ExtractedContent,
    FieldSpec,
    OleFormatRegistry,
    StreamFormatSpec,
    parse_ole,
)


class _Entry:
    clsid = "11111111-2222-3333-4444-555555555555"

    def getctime(self):
        return None

    def getmtime(self):
        return None


class _FakeOleFile:
    def __init__(self, _stream):
        self.root = _Entry()
        self.parsing_issues = []

    def __enter__(self):
        return self

    def __exit__(self, *_args):
        return False

    def listdir(self, *, streams, storages):
        if streams:
            return [["Vendor", "Payload"], ["Vendor", "Meta"], ["Unknown"]]
        if storages:
            return [["Vendor"]]
        raise AssertionError

    def get_size(self, path):
        return len(self._data()[tuple(path)])

    def openstream(self, path):
        return io.BytesIO(self._data()[tuple(path)])

    def getclsid(self, path):
        return _Entry.clsid if tuple(path) == ("Vendor",) else None

    def getctime(self, _path):
        return None

    def getmtime(self, _path):
        return None

    def getproperties(self, *_args, **_kwargs):
        return {}

    @staticmethod
    def _data():
        return {
            ("Vendor", "Payload"): b"PAY|payload bytes",
            ("Vendor", "Meta"): b"META|Vendor Object|A metadata-only result",
            ("Unknown",): b"unknown private stream bytes",
        }


def _install_fake_olefile(monkeypatch):
    module = types.ModuleType("olefile")
    module.OleFileIO = _FakeOleFile
    monkeypatch.setitem(sys.modules, "olefile", module)


def _cfb_header():
    raw = bytearray(512)
    raw[:8] = bytes.fromhex("D0CF11E0A1B11AE1")
    struct.pack_into("<HH", raw, 24, 0x003E, 3)
    struct.pack_into("<H", raw, 28, 0xFFFE)
    struct.pack_into("<HH", raw, 30, 9, 6)
    struct.pack_into("<I", raw, 40, 0)
    struct.pack_into("<I", raw, 48, 0)
    struct.pack_into("<I", raw, 56, 4096)
    struct.pack_into("<II", raw, 60, 0xFFFFFFFE, 0)
    struct.pack_into("<II", raw, 68, 0xFFFFFFFE, 0)
    struct.pack_into("<109I", raw, 76, *([0xFFFFFFFF] * 109))
    return bytes(raw)


class _MetaSchema:
    def parse(self, data):
        parts = data.split(b"|")
        if len(parts) != 3 or parts[0] != b"META":
            raise ValueError("invalid Vendor.Meta")
        return {"magic": parts[0], "name": parts[1], "description": parts[2]}


class _CompositeDecoder:
    format_id = "vendor-composite"
    priority = 200

    def decode(self, streams, parsed):
        payload_path = ("Vendor", "Payload")
        meta_path = ("Vendor", "Meta")
        if payload_path not in streams or "vendor-meta" not in parsed:
            return None
        return ExtractedContent(
            format_id=self.format_id,
            payload=streams[payload_path].split(b"|", 1)[1],
            name=parsed["vendor-meta"]["name"],
            text=parsed["vendor-meta"]["text"],
            fields={"assembly": "metadata + payload"},
            source_streams=(payload_path, meta_path),
            decoder_id="example.vendor.decoder",
            status="decoded",
            priority=self.priority,
        )


def test_schema_parser_metadata_only_result_is_retained_without_payload(monkeypatch):
    _install_fake_olefile(monkeypatch)
    registry = OleFormatRegistry().register(StreamFormatSpec(
        format_id="vendor-meta",
        stream_path=("Vendor", "Meta"),
        schema=_MetaSchema(),
        name_fields=(FieldSpec("name", encoding="utf-8"),),
        text_fields=(FieldSpec("description", encoding="utf-8"),),
        required_values={"magic": b"META"},
        storage_clsid=_Entry.clsid,
    ))

    result = parse_ole(_cfb_header(), registry=registry)
    assert result.status == "structured"
    assert len(result.decoded_formats) == 1

    decoded = result.decoded_formats[0]
    assert decoded.format_id == "vendor-meta"
    assert decoded.payload is None
    assert decoded.name == "Vendor Object"
    assert decoded.text == "A metadata-only result"
    assert decoded.source_streams == (("Vendor", "Meta"),)

    semantic = next(item for item in result.objects if item.format_id == "vendor-meta")
    assert semantic.status == "decoded"
    assert semantic.object_kind == "structured"
    assert semantic.raw_blob == _FakeOleFile._data()[("Vendor", "Meta")]
    assert semantic.payload_blob is None

    assert result.metadata["unclassified_stream_paths"] == [
        ["Vendor", "Payload"], ["Unknown"]
    ]
    assert {item.path for item in result.streams} == {
        ("Vendor", "Payload"), ("Vendor", "Meta"), ("Unknown",)
    }
    assert result.metadata["stream_catalog_complete"] is True
    assert result.metadata["stream_content_complete"] is True


def test_multistream_decoder_result_is_additive_and_preserves_original_streams(monkeypatch):
    _install_fake_olefile(monkeypatch)
    registry = OleFormatRegistry()
    registry.register(StreamFormatSpec(
        format_id="vendor-meta",
        stream_path=("Vendor", "Meta"),
        schema=_MetaSchema(),
        name_fields=(FieldSpec("name", encoding="utf-8"),),
        text_fields=(FieldSpec("description", encoding="utf-8"),),
        required_values={"magic": b"META"},
    ))
    registry.register_decoder(_CompositeDecoder())

    result = parse_ole(_cfb_header(), registry=registry)
    formats = {item.format_id: item for item in result.decoded_formats}
    assembled = formats["vendor-composite"]
    assert assembled.payload == b"payload bytes"
    assert assembled.name == "Vendor Object"
    assert assembled.source_streams == (
        ("Vendor", "Payload"), ("Vendor", "Meta")
    )

    # The raw CFB directory inventory is independent of semantic parser output.
    raw_payload = next(item for item in result.streams if item.path == ("Vendor", "Payload"))
    assert raw_payload.blob == _FakeOleFile._data()[("Vendor", "Payload")]
    assert raw_payload.sha256 is not None


def test_bad_optional_parser_does_not_drop_or_change_unknown_stream(monkeypatch):
    _install_fake_olefile(monkeypatch)

    class BrokenSchema:
        def parse(self, _data):
            raise ValueError("decoder exploded")

    registry = OleFormatRegistry().register(StreamFormatSpec(
        format_id="broken-vendor",
        stream_path=("Unknown",),
        schema=BrokenSchema(),
    ))
    result = parse_ole(_cfb_header(), registry=registry)

    unknown = next(item for item in result.streams if item.path == ("Unknown",))
    assert unknown.blob == _FakeOleFile._data()[("Unknown",)]
    assert unknown.read_status == "read"
    assert any("registered format broken-vendor" in error for error in result.errors)
    assert not result.decoded_formats


def test_registry_rejects_duplicate_ids_between_schemas_and_decoders():
    registry = OleFormatRegistry().register(StreamFormatSpec(
        format_id="same-id", stream_path=("Vendor", "Meta"), schema=_MetaSchema()
    ))
    with pytest.raises(ValueError, match="duplicate format_id"):
        registry.register_decoder(type(
            "DuplicateDecoder", (), {"format_id": "same-id", "decode": lambda self, *_: None}
        )())
