"""Property-based robustness tests for hostile CFB metadata and allocation tables."""

from __future__ import annotations

import io

from hypothesis import given, settings, strategies as st

from olecore.cfb import (
    CFB_MAGIC,
    CfbError,
    _read_directory_entries,
    _walk_sector_chain,
    inspect_cfb_header,
)


@given(st.binary(max_size=1024))
@settings(max_examples=250, deadline=None)
def test_cfb_header_parser_only_returns_valid_metadata_or_cfb_error(raw):
    """Arbitrary bytes must not leak struct/index errors from header validation."""
    try:
        info = inspect_cfb_header(raw)
    except CfbError:
        return

    assert raw.startswith(CFB_MAGIC)
    assert len(raw) >= 512
    assert info["major_version"] in (3, 4)
    assert info["sector_size"] in (512, 4096)
    assert info["mini_sector_size"] == 64


class _DirectoryOnlyCompound:
    """Minimal handle exposing a raw Directory stream but no allocation tables."""

    def __init__(self, raw: bytes):
        self.directory_fp = io.BytesIO(raw)
        self.root = None
        self.fat = None
        self.minifat = None


_CONTAINER_INFO = {
    "major_version": 3,
    "sector_size": 512,
    "mini_sector_size": 64,
    "mini_stream_cutoff": 4096,
    "mini_fat_sector_count": 0,
}


@given(
    raw=st.binary(max_size=128 * 20 + 127),
    limit=st.integers(min_value=0, max_value=20),
)
@settings(max_examples=200, deadline=None)
def test_raw_directory_parser_is_bounded_for_arbitrary_records(raw, limit):
    """Malformed names/types/links never cause an unbounded read or crash."""
    records, metadata = _read_directory_entries(
        _DirectoryOnlyCompound(raw),
        _CONTAINER_INFO,
        raw_size=512,
        max_directory_entries=limit,
    )

    assert len(records) <= limit
    assert metadata["directory_entry_count"] == len(records)
    assert metadata["directory_entry_catalog_available"] is True
    assert metadata["directory_path_index_available"] is False
    assert metadata["directory_entry_orphan_count"] == 0
    assert metadata["directory_entry_catalog_complete"] is (
        metadata["directory_entry_catalog_truncated"] is False
        and len(raw) % 128 == 0
        and len(raw) // 128 <= limit
    )
    assert all(item.is_referenced is None for item in records)
    assert all(len(item.raw_name) == 64 for item in records)
    assert all(item.directory_id == index for index, item in enumerate(records))


@given(
    start=st.integers(min_value=0, max_value=0xFFFFFFFF),
    size=st.integers(min_value=0, max_value=2**31),
    table=st.lists(
        st.integers(min_value=0, max_value=0xFFFFFFFF),
        min_size=0,
        max_size=128,
    ),
    unit_size=st.sampled_from((64, 512, 4096)),
)
@settings(max_examples=400, deadline=None)
def test_sector_chain_walker_is_bounded_for_arbitrary_allocation_tables(
    start, size, table, unit_size
):
    """Any 32-bit allocation table terminates with a bounded, explicit status."""
    chain, expected, status = _walk_sector_chain(start, size, table, unit_size)

    expected_count = (size + unit_size - 1) // unit_size if size else 0
    assert expected == expected_count
    assert len(chain) <= len(table)
    assert len(set(chain)) == len(chain)
    assert all(0 <= sector_id < len(table) for sector_id in chain)
    assert status in {
        "invalid_sector_size",
        "empty",
        "empty_stream_has_start_sector",
        "allocation_table_unavailable",
        "special_sector_marker",
        "reserved_sector_marker",
        "sector_id_out_of_range",
        "sector_chain_cycle",
        "sector_chain_step_limit",
        "chain_shorter_than_declared",
        "chain_longer_than_declared",
        "complete",
    }


def test_sector_chain_walker_detects_each_terminal_marker():
    end_of_chain, _, status = _walk_sector_chain(
        0, 512, [0xFFFFFFFE], 512
    )
    assert end_of_chain == (0,)
    assert status == "complete"

    _, _, free_status = _walk_sector_chain(0, 512, [0xFFFFFFFF], 512)
    _, _, fat_status = _walk_sector_chain(0, 512, [0xFFFFFFFD], 512)
    _, _, difat_status = _walk_sector_chain(0, 512, [0xFFFFFFFC], 512)
    assert free_status == "special_sector_marker"
    assert fat_status == "special_sector_marker"
    assert difat_status == "special_sector_marker"


def test_sector_chain_walker_detects_short_and_long_chains():
    _, short_expected, short_status = _walk_sector_chain(
        0, 1024, [0xFFFFFFFE], 512
    )
    _, long_expected, long_status = _walk_sector_chain(
        0, 512, [1, 0xFFFFFFFE], 512
    )
    assert short_expected == 2
    assert short_status == "chain_shorter_than_declared"
    assert long_expected == 1
    assert long_status == "chain_longer_than_declared"
