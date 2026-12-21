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
