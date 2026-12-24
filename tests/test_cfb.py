from __future__ import annotations

import pytest

from olecore import CfbpyCompoundFileBuilder, parse_ole, patch_compound_file


def _cfb():
    pytest.importorskip("cfbpy")
    pytest.importorskip("olefile")
    return CfbpyCompoundFileBuilder().build({
        ("Document", "SmallStream"): b"small data",
        ("Document", "LargeStream"): b"L" * 5000,
        ("RootData",): b"root stream",
    })


def test_cfb_reader_preserves_every_stream_and_storage():
    raw = _cfb()
    parsed = parse_ole(raw)
    assert parsed.is_ole is True
    assert parsed.object_type == "OLE_COMPOUND_FILE"
    assert parsed.container_info["major_version"] == 3
    assert parsed.container_info["sector_size"] == 512
    assert parsed.metadata["stream_count"] == 3
    assert parsed.metadata["storage_count"] >= 2
    assert parsed.metadata["directory_record_validation_complete"] is True
    assert parsed.metadata["directory_record_semantically_valid"] is True
    assert parsed.metadata["directory_tree_validation_complete"] is True
    assert parsed.metadata["directory_tree_name_order_complete"] is True
    assert parsed.metadata["directory_tree_valid"] is True
    assert parsed.metadata["sector_chain_catalog_available"] is True
    assert parsed.metadata["sector_chain_entry_count"] >= 4
    assert all(entry.sector_chain_status in {"complete", "empty"} for entry in parsed.directory_entries if entry.sector_chain_kind)
    assert all(stream.directory_id is not None for stream in parsed.streams)
    stream_map = {item.path: item.blob for item in parsed.streams}
    assert stream_map[("Document", "SmallStream")] == b"small data"
    assert stream_map[("Document", "LargeStream")] == b"L" * 5000
    assert stream_map[("RootData",)] == b"root stream"
    assert parsed.status == "opaque"
    assert parsed.declared_name is None


def test_fixed_length_stream_patch_keeps_cfb_valid_and_does_not_mutate_source():
    raw = _cfb()
    patched = patch_compound_file(
        raw,
        {
            ("Document", "SmallStream"): b"PATCHED!!!",
            ("Document", "LargeStream"): b"P" * 5000,
        },
    )
    original = parse_ole(raw)
    updated = parse_ole(patched)
    original_map = {item.path: item.blob for item in original.streams}
    updated_map = {item.path: item.blob for item in updated.streams}
    assert original_map[("Document", "SmallStream")] == b"small data"
    assert updated_map[("Document", "SmallStream")] == b"PATCHED!!!"
    assert updated_map[("Document", "LargeStream")] == b"P" * 5000
    assert patched != raw


def test_fixed_length_stream_patch_refuses_resize():
    raw = _cfb()
    with pytest.raises(ValueError, match="fixed-size update required"):
        patch_compound_file(raw, {("Document", "SmallStream"): b"changed length"})


def _native_object(payload: bytes) -> bytes:
    import struct
    body = (
        struct.pack("<H", 2)
        + b"nested.bin\x00"
        + b"source\x00"
        + struct.pack("<II", 0, 0)
        + b"temp\x00"
        + struct.pack("<I", len(payload))
        + payload
    )
    return struct.pack("<I", len(body)) + body


def test_nested_cfb_objects_track_parent_and_respect_depth_and_duplicate_guards():
    pytest.importorskip("cfbpy")
    pytest.importorskip("olefile")

    builder = CfbpyCompoundFileBuilder()
    deepest = builder.build({("Contents",): b"deepest payload"})
    middle = builder.build({
        ("NestedObject", "\x01Ole10Native"): _native_object(deepest),
    })
    outer = builder.build({
        ("ObjectA", "\x01Ole10Native"): _native_object(middle),
        ("ObjectB", "\x01Ole10Native"): _native_object(middle),
    })

    parsed = parse_ole(outer, max_nesting_depth=2)
    objects = {item.storage_path: item for item in parsed.objects}
    parent_a = objects[("ObjectA",)]
    parent_b = objects[("ObjectB",)]

    assert len(parent_a.nested_objects) == 1
    child = parent_a.nested_objects[0]
    assert child.parent_object_id == parent_a.object_id
    assert child.nesting_level == 1
    assert child.fields["nested_parse_status"] == "opaque"
    assert parent_b.fields["nested_parse_status"] == "duplicate_or_cyclic_payload_skipped"

    shallow = parse_ole(outer, max_nesting_depth=0)
    shallow_obj = next(item for item in shallow.objects if item.storage_path == ("ObjectA",))
    assert shallow_obj.fields["nested_parse_status"] == "max_nesting_depth_reached"
