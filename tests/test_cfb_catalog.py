from __future__ import annotations

import io
import struct
import sys
import types
from datetime import datetime

import pytest

from olecore import CFB_MAGIC, catalog_cfb, parse_ole, read_cfb_catalog
from olecore.cfb import CfbError, inspect_cfb_header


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
    struct.pack_into("<I", raw, 48, 0)
    struct.pack_into("<I", raw, 56, 4096)
    struct.pack_into("<II", raw, 60, 0xFFFFFFFE, 0)
    struct.pack_into("<II", raw, 68, 0xFFFFFFFE, 0)
    struct.pack_into("<109I", raw, 76, *([0xFFFFFFFF] * 109))
    return bytes(raw)




def test_cfb_file_length_must_be_aligned_to_sector_size_for_v3_and_v4():
    v3 = _cfb_header()
    assert inspect_cfb_header(v3)["file_size_bytes"] == len(v3)
    with pytest.raises(CfbError, match="not sector-aligned"):
        inspect_cfb_header(v3 + b"\x00")

    v4 = _cfb_v4_header()
    assert inspect_cfb_header(v4)["file_size_bytes"] == len(v4)
    with pytest.raises(CfbError, match="not sector-aligned"):
        inspect_cfb_header(v4 + bytes(4096)[:1])


def test_header_clsid_must_be_null():
    raw = bytearray(_cfb_header())
    raw[8] = 1
    with pytest.raises(CfbError, match="CLSID_NULL"):
        inspect_cfb_header(bytes(raw))


def test_header_minor_version_is_a_warning_not_a_hard_failure():
    raw = bytearray(_cfb_header())
    struct.pack_into("<H", raw, 24, 0x0033)
    info = inspect_cfb_header(bytes(raw))
    assert info["minor_version"] == 0x0033
    assert "minor_version_should_be_0x003E" in info["header_warnings"][0]


def test_v4_header_requires_full_sector_and_zero_padding():
    raw = _cfb_v4_header()
    assert inspect_cfb_header(raw)["header_sector_size"] == 4096

    with pytest.raises(CfbError, match="truncated"):
        inspect_cfb_header(raw[:512])

    damaged = bytearray(raw)
    damaged[512] = 1
    with pytest.raises(CfbError, match="padding must be zero"):
        inspect_cfb_header(bytes(damaged))


def test_header_difat_requires_end_of_chain_when_no_difat_is_declared():
    raw = bytearray(_cfb_header())
    struct.pack_into("<I", raw, 68, 0)
    with pytest.raises(CfbError, match="first DIFAT sector must be ENDOFCHAIN"):
        inspect_cfb_header(bytes(raw))


def test_header_difat_entries_cover_declared_header_fat_sectors():
    raw = bytearray(_cfb_header())
    struct.pack_into("<I", raw, 44, 1)
    with pytest.raises(CfbError, match="header DIFAT"):
        inspect_cfb_header(bytes(raw))

    struct.pack_into("<I", raw, 76, 10)
    info = inspect_cfb_header(bytes(raw))
    assert info["fat_sector_count"] == 1
    assert info["header_difat_fat_reference_count"] == 1



def test_header_difat_rejects_duplicate_and_reserved_fat_sector_ids():
    duplicate = bytearray(_cfb_header())
    struct.pack_into("<I", duplicate, 44, 2)
    struct.pack_into("<II", duplicate, 76, 7, 7)
    with pytest.raises(CfbError, match="duplicate FAT-sector"):
        inspect_cfb_header(bytes(duplicate))

    reserved = bytearray(_cfb_header())
    struct.pack_into("<I", reserved, 44, 1)
    struct.pack_into("<I", reserved, 76, 0xFFFFFFFD)
    with pytest.raises(CfbError, match="reserved FAT-sector"):
        inspect_cfb_header(bytes(reserved))


def test_header_difat_count_must_cover_fat_references_beyond_header_capacity():
    raw = bytearray(_cfb_header())
    struct.pack_into("<I", raw, 44, 110)
    struct.pack_into("<109I", raw, 76, *range(109))
    with pytest.raises(CfbError, match="DIFAT sector count is too small"):
        inspect_cfb_header(bytes(raw))


def test_catalog_exposes_header_warnings_without_discarding_source_bytes(monkeypatch):
    raw = bytearray(_cfb_header())
    struct.pack_into("<H", raw, 24, 0x0033)
    module = types.ModuleType("olefile")
    module.OleFileIO = _FakeOleFile
    monkeypatch.setitem(sys.modules, "olefile", module)

    catalog = read_cfb_catalog(bytes(raw))
    assert catalog.raw_blob == bytes(raw)
    assert catalog.metadata["header_validation_complete"] is True
    assert catalog.metadata["header_warning_count"] == 1
    assert catalog.metadata["header_warnings"][0].startswith("minor_version_should_be_0x003E")



def test_parse_ole_preserves_original_bytes_when_header_validation_fails():
    raw = bytearray(_cfb_header())
    raw[8] = 1  # Header CLSID must be CLSID_NULL.

    result = parse_ole(bytes(raw))

    assert result.is_ole is True
    assert result.object_type == "OLE"
    assert result.status == "invalid_ole"
    assert result.raw_blob == bytes(raw)
    assert result.errors == ["CFB header CLSID must be CLSID_NULL"]
    assert result.streams == []
    assert result.directory_entries == []



def test_parse_ole_preserves_bytes_when_final_cfb_sector_is_truncated():
    raw = _cfb_header() + b"\\x00"

    result = parse_ole(raw)

    assert result.status == "invalid_ole"
    assert result.raw_blob == raw
    assert "not sector-aligned" in result.errors[0]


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


class _DirectoryStream(io.BytesIO):
    @property
    def size(self):
        return len(self.getvalue())


class _TreeEntry:
    def __init__(self, sid, name, entry_type, kids=()):
        self.sid = sid
        self.name = name
        self.entry_type = entry_type
        self.kids = list(kids)


class _FakeOleFileWithDirectory(_FakeOleFile):
    def __init__(self, stream):
        super().__init__(stream)
        leaf = _TreeEntry(2, "Payload", 2)
        unlinked = _TreeEntry(3, "Meta", 2)
        storage = _TreeEntry(1, "Vendor", 1, [unlinked, leaf])
        self.root = _TreeEntry(0, "Root Entry", 5, [storage])
        self.fat = [0xFFFFFFFF] * 32
        self.fat[10] = 0xFFFFFFFE  # Root MiniStream's FAT sector.
        self.minifat = [0xFFFFFFFF] * 32
        self.minifat[7] = 0xFFFFFFFE
        self.minifat[9] = 9  # deliberate MiniFAT cycle in a linked stream
        self.directory_fp = _DirectoryStream(b"".join([
            _directory_record("Root Entry", 5, child_id=1, start_sector=10, size=512),
            _directory_record("Vendor", 1, child_id=2, clsid="11111111-2222-3333-4444-555555555555", state_bits=34),
            _directory_record("Payload", 2, left_id=3, start_sector=7, size=3),
            _directory_record("Meta", 2, start_sector=9, size=12, color=0),
            _directory_record("BadPointer", 2, right_id=99, start_sector=50, size=12),
            _directory_record("", 0, color=0),
        ]))


def _directory_record(name, entry_type, *, left_id=0xFFFFFFFF,
                      right_id=0xFFFFFFFF, child_id=0xFFFFFFFF,
                      start_sector=0, size=0, clsid=None, state_bits=0, color=1):
    import uuid
    raw_name = (name.encode("utf-16le") + b"\x00\x00") if name else b""
    raw_name = raw_name.ljust(64, b"\x00")
    clsid_raw = uuid.UUID(clsid).bytes_le if clsid else bytes(16)
    size_low = size & 0xFFFFFFFF
    size_high = (size >> 32) & 0xFFFFFFFF
    return struct.pack(
        "<64sHBBIII16sIQQIII",
        raw_name, (len(name.encode("utf-16le")) + 2) if name else 0,
        entry_type, color, left_id, right_id, child_id, clsid_raw,
        state_bits, 0, 0, start_sector, size_low, size_high,
    )




class _FakeOleFileWithOverallocatedMiniChain(_FakeOleFileWithDirectory):
    def __init__(self, stream):
        super().__init__(stream)
        self.minifat[7] = 8
        self.minifat[8] = 0xFFFFFFFE
        raw = bytearray(self.directory_fp.getvalue())
        struct.pack_into("<I", raw, 4 * 128 + 116, 0xFFFFFFFE)
        struct.pack_into("<I", raw, 4 * 128 + 120, 0)
        self.directory_fp = _DirectoryStream(bytes(raw))


def test_overallocated_stream_chain_is_reported_but_not_treated_as_invalid(monkeypatch):
    module = types.ModuleType("olefile")
    module.OleFileIO = _FakeOleFileWithOverallocatedMiniChain
    monkeypatch.setitem(sys.modules, "olefile", module)

    catalog = read_cfb_catalog(_cfb_header() + bytes(12 * 512))
    stream = next(item for item in catalog.directory_entries if item.directory_id == 2)

    assert stream.sector_chain == (7, 8)
    assert stream.sector_chain_expected_count == 1
    assert stream.sector_chain_status == "chain_longer_than_declared"
    assert catalog.metadata["sector_chain_overallocated_count"] == 1
    assert catalog.metadata["sector_chain_anomaly_count"] == 2


class _FakeOleFileWithOverlappingMiniSectors(_FakeOleFileWithDirectory):
    def __init__(self, stream):
        super().__init__(stream)
        raw = bytearray(self.directory_fp.getvalue())
        struct.pack_into("<I", raw, 3 * 128 + 116, 7)
        self.directory_fp = _DirectoryStream(bytes(raw))


def test_minifat_sector_ownership_audit_detects_two_streams_sharing_same_mini_sector(monkeypatch):
    module = types.ModuleType("olefile")
    module.OleFileIO = _FakeOleFileWithOverlappingMiniSectors
    monkeypatch.setitem(sys.modules, "olefile", module)

    catalog = read_cfb_catalog(_cfb_header() + bytes(32 * 512))
    by_id = {item.directory_id: item for item in catalog.directory_entries}

    assert catalog.metadata["sector_chain_overlap_anomaly_count"] == 1
    assert catalog.metadata["sector_chain_overlap_anomalies"][0]["chain_kind"] == "minifat"
    assert catalog.metadata["sector_chain_overlap_anomalies"][0]["sector_id"] == 7
    assert by_id[2].sector_chain_overlap_errors == ("minifat:7:shared_data_sector",)
    assert by_id[3].sector_chain_overlap_errors == ("minifat:7:shared_data_sector",)
    assert catalog.metadata["sector_chain_ownership_audit_complete"] is False


class _FakeOleFileWithOverlappingFatSectors(_FakeOleFileWithDirectory):
    def __init__(self, stream):
        super().__init__(stream)
        self.fat = [0xFFFFFFFF] * 48
        self.minifat = [0xFFFFFFFF] * 32
        for sector_id in range(7, 14):
            self.fat[sector_id] = sector_id + 1
        self.fat[14] = 0xFFFFFFFE
        self.fat[20] = 0xFFFFFFFE
        self.fat[30] = 31
        self.fat[31] = 0xFFFFFFFE
        self.fat[32] = 0xFFFFFFFE
        self.first_dir_sector = 30
        self.first_mini_fat_sector = 32
        self.minifatsect = 32
        self.num_mini_fat_sectors = 1

        raw = bytearray(self.directory_fp.getvalue())
        struct.pack_into("<I", raw, 0 * 128 + 116, 20)
        struct.pack_into("<I", raw, 2 * 128 + 116, 7)
        struct.pack_into("<I", raw, 2 * 128 + 120, 4096)
        struct.pack_into("<I", raw, 3 * 128 + 116, 7)
        struct.pack_into("<I", raw, 3 * 128 + 120, 4096)
        struct.pack_into("<I", raw, 4 * 128 + 116, 0xFFFFFFFE)
        struct.pack_into("<I", raw, 4 * 128 + 120, 0)
        self.directory_fp = _DirectoryStream(bytes(raw))


def test_fat_sector_ownership_audit_detects_shared_sectors_and_tracks_system_chains(monkeypatch):
    module = types.ModuleType("olefile")
    module.OleFileIO = _FakeOleFileWithOverlappingFatSectors
    monkeypatch.setitem(sys.modules, "olefile", module)

    header = bytearray(_cfb_header())
    struct.pack_into("<I", header, 48, 30)
    struct.pack_into("<I", header, 60, 32)
    struct.pack_into("<I", header, 64, 1)
    catalog = read_cfb_catalog(bytes(header) + bytes(48 * 512))
    by_id = {item.directory_id: item for item in catalog.directory_entries}

    assert catalog.metadata["sector_chain_overlap_anomaly_count"] == 8
    assert all(
        error.endswith("shared_data_sector")
        for error in by_id[2].sector_chain_overlap_errors
    )
    assert all(
        error.endswith("shared_data_sector")
        for error in by_id[3].sector_chain_overlap_errors
    )
    assert len(by_id[2].sector_chain_overlap_errors) == 8
    assert len(by_id[3].sector_chain_overlap_errors) == 8
    assert catalog.metadata["sector_chain_system_chain_count"] == 2
    assert catalog.metadata["sector_chain_system_chain_anomalies"] == []
    assert catalog.metadata["sector_chain_ownership_audit_complete"] is False


def test_allocation_table_sector_counts_match_the_cfb_header(monkeypatch):
    module = types.ModuleType("olefile")
    module.OleFileIO = _FakeOleFileWithDirectory
    monkeypatch.setitem(sys.modules, "olefile", module)

    header = bytearray(_cfb_header())
    struct.pack_into("<I", header, 44, 1)  # Declare one FAT sector; fixture has none.
    struct.pack_into("<I", header, 76, 10)
    catalog = read_cfb_catalog(bytes(header) + bytes(12 * 512))

    assert catalog.metadata["fat_sector_count_declared"] == 1
    assert catalog.metadata["fat_sector_count_observed"] == 0
    assert catalog.metadata["sector_chain_allocation_table_anomaly_count"] == 1
    assert catalog.metadata["sector_chain_allocation_table_anomalies"][0]["code"] == "fat_sector_count_mismatch"
    assert catalog.metadata["sector_chain_ownership_audit_complete"] is False



class _FakeOleFileWithSystemChainOverlap(_FakeOleFileWithOverlappingFatSectors):
    def __init__(self, stream):
        super().__init__(stream)
        raw = bytearray(self.directory_fp.getvalue())
        struct.pack_into("<I", raw, 2 * 128 + 116, 30)
        struct.pack_into("<I", raw, 3 * 128 + 116, 0xFFFFFFFE)
        struct.pack_into("<I", raw, 3 * 128 + 120, 0)
        self.directory_fp = _DirectoryStream(bytes(raw))


def test_stream_allocation_overlapping_directory_system_chain_is_reported(monkeypatch):
    module = types.ModuleType("olefile")
    module.OleFileIO = _FakeOleFileWithSystemChainOverlap
    monkeypatch.setitem(sys.modules, "olefile", module)

    header = bytearray(_cfb_header())
    struct.pack_into("<I", header, 48, 30)
    struct.pack_into("<I", header, 60, 32)
    struct.pack_into("<I", header, 64, 1)
    catalog = read_cfb_catalog(bytes(header) + bytes(48 * 512))
    stream = next(item for item in catalog.directory_entries if item.directory_id == 2)

    assert catalog.metadata["sector_chain_overlap_anomaly_count"] == 2
    assert all(error.endswith("overlap_with_system_chain") for error in stream.sector_chain_overlap_errors)
    assert catalog.metadata["sector_chain_overlap_anomalies"][0]["code"] == "overlap_with_system_chain"


class _FakeOleFileWithDataReferencingFatSector(_FakeOleFileWithOverlappingFatSectors):
    def __init__(self, stream):
        super().__init__(stream)
        self.fat[7] = 0xFFFFFFFD


def test_data_chains_must_not_reference_sectors_reserved_for_fat(monkeypatch):
    module = types.ModuleType("olefile")
    module.OleFileIO = _FakeOleFileWithDataReferencingFatSector
    monkeypatch.setitem(sys.modules, "olefile", module)

    header = bytearray(_cfb_header())
    struct.pack_into("<I", header, 44, 1)
    struct.pack_into("<I", header, 76, 10)
    struct.pack_into("<I", header, 48, 30)
    struct.pack_into("<I", header, 60, 32)
    struct.pack_into("<I", header, 64, 1)
    catalog = read_cfb_catalog(bytes(header) + bytes(48 * 512))

    assert catalog.metadata["fat_sector_count_declared"] == 1
    assert catalog.metadata["fat_sector_count_observed"] == 1
    assert catalog.metadata["sector_chain_reserved_sector_anomaly_count"] == 2
    assert {
        item["code"] for item in catalog.metadata["sector_chain_reserved_sector_anomalies"]
    } == {"data_chain_references_fat_sector"}



class _FakeOleFileWithOrphanFatSector(_FakeOleFileWithDirectory):
    def __init__(self, stream):
        super().__init__(stream)
        self.fat[11] = 0xFFFFFFFE


def test_allocated_fat_sectors_without_directory_or_system_owners_are_reported(monkeypatch):
    module = types.ModuleType("olefile")
    module.OleFileIO = _FakeOleFileWithOrphanFatSector
    monkeypatch.setitem(sys.modules, "olefile", module)

    catalog = read_cfb_catalog(_cfb_header() + bytes(12 * 512))

    assert catalog.metadata["physical_sector_count"] == 12
    assert catalog.metadata["sector_chain_orphan_allocated_fat_sector_count"] == 1
    assert catalog.metadata["sector_chain_orphan_allocated_fat_sectors"] == [11]
    assert catalog.metadata["sector_chain_ownership_audit_complete"] is False
    assert {
        item["code"] for item in catalog.metadata["sector_chain_ownership_anomalies"]
    } == {"orphan_allocated_fat_sector"}


class _FakeOleFileWithOrphanMiniSector(_FakeOleFileWithDirectory):
    def __init__(self, stream):
        super().__init__(stream)
        self.minifat[6] = 0xFFFFFFFE


def test_allocated_minifat_sectors_without_stream_owners_are_reported(monkeypatch):
    module = types.ModuleType("olefile")
    module.OleFileIO = _FakeOleFileWithOrphanMiniSector
    monkeypatch.setitem(sys.modules, "olefile", module)

    catalog = read_cfb_catalog(_cfb_header() + bytes(12 * 512))

    assert catalog.metadata["sector_chain_orphan_allocated_mini_sector_count"] == 1
    assert catalog.metadata["sector_chain_orphan_allocated_mini_sectors"] == [6]
    assert catalog.metadata["sector_chain_ownership_audit_complete"] is False
    assert {
        item["code"] for item in catalog.metadata["sector_chain_ownership_anomalies"]
    } == {"orphan_allocated_mini_sector"}


def test_directory_inventory_includes_directory_ids_links_and_orphan_entries(monkeypatch):
    module = types.ModuleType("olefile")
    module.OleFileIO = _FakeOleFileWithDirectory
    monkeypatch.setitem(sys.modules, "olefile", module)

    catalog = read_cfb_catalog(_cfb_header())
    by_id = {item.directory_id: item for item in catalog.directory_entries}

    assert len(by_id) == 6
    assert by_id[0].entry_type_name == "root"
    assert by_id[0].color_name == "black"
    assert by_id[3].color_name == "red"
    assert by_id[0].path == ()
    assert by_id[1].path == ("Vendor",)
    assert by_id[1].clsid == "11111111-2222-3333-4444-555555555555"
    assert by_id[1].child_id == 2
    assert by_id[1].state_bits == 34
    assert by_id[2].path == ("Vendor", "Payload")
    assert by_id[2].start_sector == 7
    assert by_id[2].stream_size == 3
    assert by_id[2].left_sibling_id == 3
    assert by_id[3].name == "Meta"
    assert by_id[3].path == ("Vendor", "Meta")
    assert by_id[3].is_referenced is True
    assert by_id[4].name == "BadPointer"
    assert by_id[5].entry_type_name == "empty"
    assert catalog.metadata["directory_entry_catalog_complete"] is True
    assert catalog.metadata["directory_path_index_available"] is True
    assert catalog.metadata["directory_record_validation_complete"] is True
    assert catalog.metadata["directory_record_validation_anomaly_count"] == 0
    assert catalog.metadata["directory_record_semantically_valid"] is True
    assert catalog.metadata["directory_entry_orphan_count"] == 1
    assert catalog.metadata["unreferenced_directory_entry_ids"] == [4]
    assert catalog.metadata["directory_link_audit_complete"] is True
    assert catalog.metadata["directory_link_anomaly_count"] == 1
    assert catalog.metadata["directory_link_anomalies"][0]["code"] == "target_out_of_range"
    assert catalog.metadata["directory_tree_count"] == 2
    assert catalog.metadata["directory_tree_anomaly_count"] == 0
    assert catalog.metadata["directory_link_graph_valid"] is False
    assert catalog.metadata["directory_tree_valid"] is True
    assert by_id[4].link_errors == ("right_sibling_id:target_out_of_range",)

    stream = next(item for item in catalog.streams if item.path == ("Vendor", "Payload"))
    storage = next(item for item in catalog.storages if item.path == ("Vendor",))
    assert stream.directory_id == 2
    assert storage.directory_id == 1


class _FakeOleFileWithRedTreeRoot(_FakeOleFileWithDirectory):
    def __init__(self, stream):
        super().__init__(stream)
        raw = bytearray(self.directory_fp.getvalue())
        raw[128 + 67] = 0  # Vendor is red, but it is the root of a storage tree.
        self.directory_fp = _DirectoryStream(bytes(raw))


def test_directory_tree_audit_detects_red_root(monkeypatch):
    module = types.ModuleType("olefile")
    module.OleFileIO = _FakeOleFileWithRedTreeRoot
    monkeypatch.setitem(sys.modules, "olefile", module)

    catalog = read_cfb_catalog(_cfb_header())
    assert catalog.metadata["directory_tree_validation_complete"] is True
    assert catalog.metadata["directory_tree_valid"] is False
    assert catalog.metadata["directory_tree_anomaly_count"] == 1
    assert catalog.metadata["directory_tree_anomalies"][0]["code"] == "tree_root_not_black"
    assert "color:tree_root_not_black" in catalog.directory_entries[1].link_errors


class _FakeOleFileWithDirectoryCycle(_FakeOleFileWithDirectory):
    def __init__(self, stream):
        super().__init__(stream)
        raw = bytearray(self.directory_fp.getvalue())
        # Meta.right -> Payload while Payload.left -> Meta.
        raw[3 * 128 + 72:3 * 128 + 76] = struct.pack("<I", 2)
        self.directory_fp = _DirectoryStream(bytes(raw))


def test_directory_link_audit_detects_graph_and_red_black_tree_cycles(monkeypatch):
    module = types.ModuleType("olefile")
    module.OleFileIO = _FakeOleFileWithDirectoryCycle
    monkeypatch.setitem(sys.modules, "olefile", module)

    catalog = read_cfb_catalog(_cfb_header())
    link_codes = {item["code"] for item in catalog.metadata["directory_link_anomalies"]}
    tree_codes = {item["code"] for item in catalog.metadata["directory_tree_anomalies"]}

    assert "link_cycle" in link_codes
    assert "multiple_incoming_references" in link_codes
    assert "tree_cycle" in tree_codes
    assert catalog.metadata["directory_link_audit_complete"] is True
    assert catalog.metadata["directory_tree_valid"] is False



class _FakeOleFileWithInvalidDirectoryRecords(_FakeOleFileWithDirectory):
    def __init__(self, stream):
        super().__init__(stream)
        raw = bytearray(self.directory_fp.getvalue())
        # Stream entry 2: non-zero CLSID and timestamps, plus an illegal name.
        raw[2 * 128:2 * 128 + 64] = (
            "Pay/oad".encode("utf-16le") + bytes((0, 0))
        ).ljust(64, bytes((0,)))
        raw[2 * 128 + 80:2 * 128 + 96] = bytes(range(1, 17))
        struct.pack_into("<Q", raw, 2 * 128 + 100, 1)
        struct.pack_into("<Q", raw, 2 * 128 + 108, 2)
        # Storage entry 1 must have zero start sector and size.
        struct.pack_into("<I", raw, 1 * 128 + 116, 5)
        struct.pack_into("<I", raw, 1 * 128 + 120, 9)
        # Object type 3 is not a valid MS-CFB Directory object type.
        raw[4 * 128 + 66] = 3
        self.directory_fp = _DirectoryStream(bytes(raw))


def test_directory_record_semantic_validation_reports_invalid_fields(monkeypatch):
    module = types.ModuleType("olefile")
    module.OleFileIO = _FakeOleFileWithInvalidDirectoryRecords
    monkeypatch.setitem(sys.modules, "olefile", module)

    catalog = read_cfb_catalog(_cfb_header())
    by_id = {item.directory_id: item for item in catalog.directory_entries}

    assert "clsid:stream_clsid_must_be_zero" in by_id[2].validation_errors
    assert "created_filetime:stream_creation_time_must_be_zero" in by_id[2].validation_errors
    assert "modified_filetime:stream_modified_time_must_be_zero" in by_id[2].validation_errors
    assert "name:contains_illegal_character" in by_id[2].validation_errors
    assert "start_sector:storage_start_sector_must_be_zero" in by_id[1].validation_errors
    assert "stream_size:storage_size_must_be_zero" in by_id[1].validation_errors
    assert "entry_type:invalid_object_type" in by_id[4].validation_errors
    assert catalog.metadata["directory_record_validation_anomaly_count"] >= 7
    assert catalog.metadata["directory_record_semantically_valid"] is False


class _FakeOleFileWithBadNameOrdering(_FakeOleFileWithDirectory):
    def __init__(self, stream):
        super().__init__(stream)
        raw = bytearray(self.directory_fp.getvalue())
        # A left child must sort before its parent; ZetaMeta is longer than Payload.
        bad = _directory_record("ZetaMeta", 2, start_sector=9, size=12, color=0)
        raw[3 * 128:4 * 128] = bad
        self.directory_fp = _DirectoryStream(bytes(raw))


def test_directory_tree_audit_checks_case_insensitive_bst_name_order(monkeypatch):
    module = types.ModuleType("olefile")
    module.OleFileIO = _FakeOleFileWithBadNameOrdering
    monkeypatch.setitem(sys.modules, "olefile", module)

    catalog = read_cfb_catalog(_cfb_header())
    codes = {item["code"] for item in catalog.metadata["directory_tree_anomalies"]}
    assert "name_not_less_than_upper_bound" in codes
    assert catalog.metadata["directory_tree_valid"] is False



class _FakeOleFileWithLegacyV3HighSize(_FakeOleFileWithDirectory):
    def __init__(self, stream):
        super().__init__(stream)
        raw = bytearray(self.directory_fp.getvalue())
        struct.pack_into("<I", raw, 2 * 128 + 124, 0x12345678)
        self.directory_fp = _DirectoryStream(bytes(raw))


def test_v3_nonzero_high_size_dword_is_a_compatibility_warning(monkeypatch):
    module = types.ModuleType("olefile")
    module.OleFileIO = _FakeOleFileWithLegacyV3HighSize
    monkeypatch.setitem(sys.modules, "olefile", module)

    catalog = read_cfb_catalog(_cfb_header())
    stream = next(item for item in catalog.directory_entries if item.directory_id == 2)

    assert stream.stream_size == 3
    assert stream.stream_size_high == 0x12345678
    assert catalog.metadata["directory_v3_nonzero_size_high_dword_count"] == 1
    assert catalog.metadata["directory_record_validation_warning_count"] >= 1
    assert catalog.metadata["directory_record_semantically_valid"] is True



class _FakeOleFileWithV3OversizedStream(_FakeOleFileWithDirectory):
    def __init__(self, stream):
        super().__init__(stream)
        raw = bytearray(self.directory_fp.getvalue())
        struct.pack_into("<I", raw, 2 * 128 + 120, 0x80000001)
        self.directory_fp = _DirectoryStream(bytes(raw))


def test_v3_stream_over_2gib_is_a_record_validation_error(monkeypatch):
    module = types.ModuleType("olefile")
    module.OleFileIO = _FakeOleFileWithV3OversizedStream
    monkeypatch.setitem(sys.modules, "olefile", module)

    catalog = read_cfb_catalog(_cfb_header())
    stream = next(item for item in catalog.directory_entries if item.directory_id == 2)

    assert "stream_size:v3_stream_size_exceeds_2gib_limit" in stream.validation_errors
    assert catalog.metadata["directory_record_semantically_valid"] is False


class _FakeOleFileWithCorruptFreeEntry(_FakeOleFileWithDirectory):
    def __init__(self, stream):
        super().__init__(stream)
        raw = bytearray(self.directory_fp.getvalue())
        raw[5 * 128 + 67] = 1  # Free entries are zero-filled except NOSTREAM links.
        self.directory_fp = _DirectoryStream(bytes(raw))


def test_unallocated_directory_entry_must_be_zero_filled_except_pointers(monkeypatch):
    module = types.ModuleType("olefile")
    module.OleFileIO = _FakeOleFileWithCorruptFreeEntry
    monkeypatch.setitem(sys.modules, "olefile", module)

    catalog = read_cfb_catalog(_cfb_header())
    free_entry = catalog.directory_entries[5]

    assert free_entry.entry_type_name == "empty"
    assert free_entry.color_name == "black"
    assert "color:nonzero_field_in_unallocated_entry" in free_entry.validation_errors
    assert catalog.metadata["directory_record_semantically_valid"] is False



class _FakeOleFileWithValidStorageTimes(_FakeOleFileWithDirectory):
    def __init__(self, stream):
        super().__init__(stream)
        raw = bytearray(self.directory_fp.getvalue())
        struct.pack_into("<Q", raw, 0 * 128 + 108, 123456)
        struct.pack_into("<Q", raw, 1 * 128 + 100, 234567)
        struct.pack_into("<Q", raw, 1 * 128 + 108, 345678)
        self.directory_fp = _DirectoryStream(bytes(raw))


def test_storage_and_root_metadata_fields_are_meaningful(monkeypatch):
    module = types.ModuleType("olefile")
    module.OleFileIO = _FakeOleFileWithValidStorageTimes
    monkeypatch.setitem(sys.modules, "olefile", module)

    catalog = read_cfb_catalog(_cfb_header())
    by_id = {item.directory_id: item for item in catalog.directory_entries}

    assert by_id[0].modified_filetime == 123456
    assert by_id[1].created_filetime == 234567
    assert by_id[1].modified_filetime == 345678
    assert catalog.metadata["directory_record_validation_anomaly_count"] == 0
    assert catalog.metadata["directory_record_semantically_valid"] is True


def _cfb_v4_header():
    raw = bytearray(4096)
    raw[:8] = CFB_MAGIC
    struct.pack_into("<HH", raw, 24, 0x003E, 4)
    struct.pack_into("<H", raw, 28, 0xFFFE)
    struct.pack_into("<HH", raw, 30, 12, 6)
    struct.pack_into("<I", raw, 40, 1)
    struct.pack_into("<I", raw, 48, 0)
    struct.pack_into("<I", raw, 56, 4096)
    struct.pack_into("<II", raw, 60, 0xFFFFFFFE, 0)
    struct.pack_into("<II", raw, 68, 0xFFFFFFFE, 0)
    struct.pack_into("<109I", raw, 76, *([0xFFFFFFFF] * 109))
    return bytes(raw)



class _FakeV4WithDirectorySectorMetadata(_FakeOleFileWithDirectory):
    def __init__(self, stream):
        super().__init__(stream)
        self.first_dir_sector = 30
        self.fat[30] = 0xFFFFFFFE


def test_v4_directory_sector_count_must_match_directory_chain(monkeypatch):
    module = types.ModuleType("olefile")
    module.OleFileIO = _FakeV4WithDirectorySectorMetadata
    monkeypatch.setitem(sys.modules, "olefile", module)

    header = bytearray(_cfb_v4_header())
    struct.pack_into("<I", header, 40, 2)
    catalog = read_cfb_catalog(bytes(header) + bytes(48 * 4096))

    assert catalog.container_info["directory_sector_count"] == 2
    assert {
        item.get("code")
        for item in catalog.metadata["sector_chain_system_chain_anomalies"]
    } == {"v4_directory_sector_count_mismatch"}
    assert catalog.metadata["sector_chain_ownership_audit_complete"] is False


def test_v4_stream_size_uses_full_64_bit_value(monkeypatch):
    class _FakeV4(_FakeOleFileWithDirectory):
        def __init__(self, stream):
            super().__init__(stream)
            raw = bytearray(self.directory_fp.getvalue())
            struct.pack_into("<I", raw, 2 * 128 + 120, 0x12345678)
            struct.pack_into("<I", raw, 2 * 128 + 124, 1)
            self.directory_fp = _DirectoryStream(bytes(raw))

    module = types.ModuleType("olefile")
    module.OleFileIO = _FakeV4
    monkeypatch.setitem(sys.modules, "olefile", module)

    catalog = read_cfb_catalog(_cfb_v4_header())
    stream = next(item for item in catalog.directory_entries if item.directory_id == 2)

    assert stream.stream_size_low == 0x12345678
    assert stream.stream_size_high == 1
    assert stream.stream_size == 0x112345678
    assert catalog.container_info["major_version"] == 4


def test_directory_inventory_limit_marks_catalog_as_truncated(monkeypatch):
    module = types.ModuleType("olefile")
    module.OleFileIO = _FakeOleFileWithDirectory
    monkeypatch.setitem(sys.modules, "olefile", module)

    catalog = read_cfb_catalog(_cfb_header(), max_directory_entries=2)
    assert len(catalog.directory_entries) == 2
    assert catalog.metadata["directory_entry_catalog_complete"] is False
    assert catalog.metadata["directory_entry_catalog_truncated"] is True
    assert catalog.metadata["directory_record_validation_complete"] is False
    assert catalog.metadata["directory_record_semantically_valid"] is False
    assert catalog.metadata["directory_entry_count_total"] == 6
    assert catalog.metadata["directory_link_audit_complete"] is False
    assert catalog.metadata["directory_link_unresolved_reference_count"] == 1


def test_parse_ole_exposes_same_directory_inventory_and_applies_limit(monkeypatch):
    module = types.ModuleType("olefile")
    module.OleFileIO = _FakeOleFileWithDirectory
    monkeypatch.setitem(sys.modules, "olefile", module)

    parsed = parse_ole(_cfb_header(), max_directory_entries=3)
    assert len(parsed.directory_entries) == 3
    assert parsed.metadata["directory_entry_catalog_truncated"] is True
    assert parsed.metadata["directory_entry_catalog_complete"] is False
    assert any(item.directory_id == 2 and item.path == ("Vendor", "Payload") for item in parsed.streams)


def test_fat_and_minifat_chains_map_to_original_file_offsets_and_detect_cycles(monkeypatch):
    module = types.ModuleType("olefile")
    module.OleFileIO = _FakeOleFileWithDirectory
    monkeypatch.setitem(sys.modules, "olefile", module)

    raw = _cfb_header() + bytes(12 * 512)
    catalog = read_cfb_catalog(raw)
    by_id = {item.directory_id: item for item in catalog.directory_entries}

    assert by_id[0].sector_chain_kind == "fat"
    assert by_id[0].sector_chain == (10,)
    assert by_id[0].sector_chain_file_offsets == (5632,)
    assert by_id[0].sector_chain_status == "complete"

    assert by_id[2].is_mini_stream is True
    assert by_id[2].sector_chain_kind == "minifat"
    assert by_id[2].sector_chain == (7,)
    assert by_id[2].sector_chain_file_offsets == (6080,)
    assert by_id[2].sector_chain_status == "complete"
    assert by_id[2].sector_chain_mapping_status == "mapped"

    assert by_id[3].sector_chain_status == "sector_chain_cycle"
    assert by_id[3].sector_chain_mapping_status == "mini_sector_outside_root_stream"
    assert by_id[4].sector_chain_status == "sector_id_out_of_range"
    assert catalog.metadata["sector_chain_anomaly_count"] == 2
    assert catalog.metadata["sector_chain_catalog_complete"] is False
