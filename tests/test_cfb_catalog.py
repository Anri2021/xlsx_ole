from __future__ import annotations

import io
import struct
import sys
import types
from datetime import datetime

import pytest

from olecore import CFB_MAGIC, catalog_cfb, read_cfb_catalog


class _Entry:
    clsid = "11111111-2222-3333-4444-555555555555"

    def getctime(self):
        return (2024, 1, 2, 3, 4, 5)

    def getmtime(self):
        return (2025, 2, 3, 4, 5, 6)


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
        raise AssertionError("one of streams/storages should be true")

    def get_size(self, path):
        return len(self._data()[tuple(path)])

    def openstream(self, path):
        return io.BytesIO(self._data()[tuple(path)])

    def getclsid(self, path):
        return _Entry.clsid if tuple(path) == ("Vendor",) else None

    def getctime(self, path):
        return (2024, 1, 2, 3, 4, 5)

    def getmtime(self, path):
        return (2025, 2, 3, 4, 5, 6)

    def getproperties(self, *_args, **_kwargs):
        return {}

    @staticmethod
    def _data():
        return {
            ("Vendor", "Payload"): b"PAY",
            ("Vendor", "Meta"): b"META-DATA",
            ("Unknown",): b"XYZ",
        }


def _install_fake_olefile(monkeypatch):
    module = types.ModuleType("olefile")
    module.OleFileIO = _FakeOleFile
    monkeypatch.setitem(sys.modules, "olefile", module)


def _cfb_header():
    raw = bytearray(512)
    raw[:8] = CFB_MAGIC
    struct.pack_into("<HH", raw, 24, 0x003E, 3)
    struct.pack_into("<H", raw, 28, 0xFFFE)
    struct.pack_into("<HH", raw, 30, 9, 6)
    struct.pack_into("<I", raw, 40, 0)
    struct.pack_into("<I", raw, 56, 4096)
    return bytes(raw)


def test_generic_catalog_lists_all_streams_and_storages_without_format_parsers(monkeypatch):
    _install_fake_olefile(monkeypatch)
    catalog = read_cfb_catalog(_cfb_header())

    assert catalog.container_info["major_version"] == 3
    assert catalog.metadata["stream_catalog_complete"] is True
    assert catalog.metadata["stream_content_complete"] is True
    assert catalog.metadata["stream_count"] == 3
    assert ("Vendor",) in [item.path for item in catalog.storages]
    assert catalog.stream_data[("Vendor", "Payload")] == b"PAY"
    assert catalog.stream_data[("Unknown",)] == b"XYZ"

    record = next(item for item in catalog.streams if item.path == ("Vendor", "Meta"))
    assert record.sha256 is not None
    assert record.read_status == "read"
    assert record.blob == catalog.stream_data[record.path]


def test_generic_catalog_preserves_directory_entries_when_streams_are_limited(monkeypatch):
    _install_fake_olefile(monkeypatch)
    catalog = read_cfb_catalog(
        _cfb_header(), max_stream_bytes=6, max_total_stream_bytes=5
    )

    assert catalog.metadata["stream_catalog_complete"] is True
    assert catalog.metadata["stream_content_complete"] is False
    assert catalog.stream_data[("Vendor", "Payload")] == b"PAY"
    assert ("Vendor", "Meta") not in catalog.stream_data
    assert ("Unknown",) not in catalog.stream_data

    meta = next(item for item in catalog.streams if item.path == ("Vendor", "Meta"))
    unknown = next(item for item in catalog.streams if item.path == ("Unknown",))
    assert meta.size == len(b"META-DATA")
    assert meta.read_status == "skipped_size_limit"
    assert unknown.size == len(b"XYZ")
    assert unknown.read_status == "skipped_total_limit"
    assert catalog.metadata["unread_stream_paths"] == [
        ["Vendor", "Meta"], ["Unknown"]
    ]


def test_catalog_cfb_can_be_used_with_an_already_open_container(monkeypatch):
    _install_fake_olefile(monkeypatch)
    raw = _cfb_header()
    compound = _FakeOleFile(io.BytesIO(raw))
    catalog = catalog_cfb(compound, raw, include_stream_blobs=False)

    assert catalog.stream_data[("Vendor", "Payload")] == b"PAY"
    assert all(item.blob is None for item in catalog.streams)
    assert len(catalog.streams) == len(catalog.stream_paths)


def test_generic_catalog_rejects_invalid_cfb_header():
    with pytest.raises(ValueError, match="shorter than 512"):
        read_cfb_catalog(b"not a CFB file")
