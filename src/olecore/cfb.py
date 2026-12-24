"""Generic Compound File Binary (CFB) catalog reader.

This module knows only the CFB container structure. It does not interpret
CompObj, Ole, Ole10Native, Property Sets, Office documents, or vendor streams.
All Storage/Stream directory entries are catalogued; semantic parsers are
layered on top by parser.py and the optional registry.
"""
from __future__ import annotations

import hashlib
import io
import struct
import uuid
from dataclasses import dataclass, field, replace
from datetime import datetime
from pathlib import Path
from typing import Any

from .model import CfbDirectoryEntry, StorageRecord, StreamRecord

CFB_MAGIC = bytes.fromhex("D0CF11E0A1B11AE1")


class CfbError(ValueError):
    """Invalid CFB structure or unsupported container."""


@dataclass
class CfbCatalog:
    """Lossless directory catalog of a CFB file.

    stream_data always contains bytes for streams successfully read,
    independent of StreamRecord.blob. Set include_stream_blobs=False to avoid
    a second copy in the public stream record while semantic parsers still
    have temporary access to the bytes.
    """

    raw_blob: bytes
    container_info: dict[str, Any]
    streams: list[StreamRecord] = field(default_factory=list)
    storages: list[StorageRecord] = field(default_factory=list)
    stream_data: dict[tuple[str, ...], bytes] = field(default_factory=dict)
    storage_clsids: dict[tuple[str, ...], str | None] = field(default_factory=dict)
    stream_paths: list[list[str]] = field(default_factory=list)
    storage_paths: list[list[str]] = field(default_factory=list)
    directory_entries: list[CfbDirectoryEntry] = field(default_factory=list)
    metadata: dict[str, Any] = field(default_factory=dict)
    errors: list[str] = field(default_factory=list)


def _read_source(source: Any) -> bytes:
    if isinstance(source, (bytes, bytearray, memoryview)):
        return bytes(source)
    if isinstance(source, (str, Path)):
        return Path(source).read_bytes()
    if hasattr(source, "read"):
        value = source.read()
        if not isinstance(value, (bytes, bytearray, memoryview)):
            raise TypeError("file-like source must return bytes")
        return bytes(value)
    raise TypeError("source must be bytes-like, a filesystem path, or a binary file object")


def inspect_cfb_header(raw: bytes) -> dict[str, Any]:
    """Validate the fixed CFB header and return normalized metadata.

    MUST-level structural violations raise CfbError. SHOULD-level compatibility
    recommendations are returned in header_warnings so callers can keep
    inspecting the original byte stream without silent repair.
    """
    raw = bytes(raw)
    if len(raw) < 512:
        raise CfbError("CFB header is shorter than 512 bytes")
    if raw[:8] != CFB_MAGIC:
        raise CfbError("CFB signature is not present")

    header_clsid = raw[8:24]
    minor, major = struct.unpack_from("<HH", raw, 24)
    byte_order = struct.unpack_from("<H", raw, 28)[0]
    sector_shift, mini_shift = struct.unpack_from("<HH", raw, 30)
    if byte_order != 0xFFFE or sector_shift not in (9, 12) or mini_shift != 6:
        raise CfbError("invalid CFB byte order or sector shifts")
    if major not in (3, 4) or (major == 3 and sector_shift != 9) or (major == 4 and sector_shift != 12):
        raise CfbError("CFB major version and sector size are inconsistent")

    sector_size = 1 << sector_shift
    if len(raw) < sector_size:
        raise CfbError(
            "CFB version {} header sector is truncated: expected at least {} bytes".format(
                major, sector_size
            )
        )
    trailing_bytes = (len(raw) - sector_size) % sector_size
    if trailing_bytes:
        raise CfbError(
            "CFB file length is not sector-aligned: {} trailing byte(s) after the last complete sector".format(
                trailing_bytes
            )
        )
    if header_clsid != bytes(16):
        raise CfbError("CFB header CLSID must be CLSID_NULL")
    if raw[34:40] != bytes(6):
        raise CfbError("CFB reserved header bytes must be zero")
    if major == 4 and any(raw[512:sector_size]):
        raise CfbError("CFB v4 header-sector padding must be zero")

    directory_sector_count = struct.unpack_from("<I", raw, 40)[0]
    fat_sector_count = struct.unpack_from("<I", raw, 44)[0]
    first_directory_sector = struct.unpack_from("<I", raw, 48)[0]
    transaction_signature = struct.unpack_from("<I", raw, 52)[0]
    mini_stream_cutoff = struct.unpack_from("<I", raw, 56)[0]
    first_mini_fat_sector = struct.unpack_from("<I", raw, 60)[0]
    mini_fat_sector_count = struct.unpack_from("<I", raw, 64)[0]
    first_difat_sector = struct.unpack_from("<I", raw, 68)[0]
    difat_sector_count = struct.unpack_from("<I", raw, 72)[0]
    header_difat_entries = struct.unpack_from("<109I", raw, 76)

    if major == 3 and directory_sector_count != 0:
        raise CfbError("CFB v3 directory sector count must be zero")
    if mini_stream_cutoff != 4096:
        raise CfbError("CFB mini stream cutoff must be 4096 bytes")

    if first_directory_sector >= 0xFFFFFFFA:
        raise CfbError("CFB first directory sector is not a regular sector number")

    header_warnings: list[str] = []
    if minor != 0x003E:
        header_warnings.append(
            "minor_version_should_be_0x003E (observed 0x{:04X})".format(minor)
        )

    header_fat_sector_ids = [
        sector_id for sector_id in header_difat_entries
        if sector_id != 0xFFFFFFFF
    ]
    if any(sector_id >= 0xFFFFFFFA for sector_id in header_fat_sector_ids):
        raise CfbError("CFB header DIFAT contains a reserved FAT-sector location")
    if len(set(header_fat_sector_ids)) != len(header_fat_sector_ids):
        raise CfbError("CFB header DIFAT contains duplicate FAT-sector locations")
    expected_header_fat_refs = min(fat_sector_count, 109)
    observed_header_fat_refs = len(header_fat_sector_ids)
    if observed_header_fat_refs < expected_header_fat_refs:
        raise CfbError(
            "CFB header DIFAT has {} FAT-sector references; {} required".format(
                observed_header_fat_refs, expected_header_fat_refs
            )
        )
    if observed_header_fat_refs > expected_header_fat_refs:
        header_warnings.append(
            "header_difat_contains_more_fat_references_than_declared"
        )

    if difat_sector_count == 0:
        if first_difat_sector != 0xFFFFFFFE:
            raise CfbError(
                "CFB first DIFAT sector must be ENDOFCHAIN when no DIFAT sectors are declared"
            )
    elif first_difat_sector >= 0xFFFFFFFA:
        raise CfbError("CFB first DIFAT sector is not a regular sector number")

    difat_entries_per_sector = (sector_size // 4) - 1
    additional_fat_refs = max(0, fat_sector_count - 109)
    required_difat_sectors = (
        (additional_fat_refs + difat_entries_per_sector - 1)
        // difat_entries_per_sector
    )
    if difat_sector_count < required_difat_sectors:
        raise CfbError(
            "CFB DIFAT sector count is too small for the declared FAT sector count"
        )
    if difat_sector_count > required_difat_sectors:
        header_warnings.append(
            "difat_sector_count_exceeds_minimum_required"
        )

    if mini_fat_sector_count == 0:
        if first_mini_fat_sector != 0xFFFFFFFE:
            header_warnings.append(
                "first_mini_fat_sector_should_be_ENDOFCHAIN_when_count_is_zero"
            )
    elif first_mini_fat_sector >= 0xFFFFFFFA:
        raise CfbError("CFB first MiniFAT sector is not a regular sector number")

    file_sector_count = max(0, (len(raw) // sector_size) - 1)
    return {
        "signature": raw[:8],
        "header_clsid": header_clsid,
        "minor_version": minor,
        "major_version": major,
        "byte_order": byte_order,
        "sector_size": sector_size,
        "mini_sector_size": 1 << mini_shift,
        "header_sector_size": sector_size,
        "header_sector_complete": True,
        "file_size_bytes": len(raw),
        "file_sector_count": file_sector_count,
        "directory_sector_count": directory_sector_count,
        "fat_sector_count": fat_sector_count,
        "first_directory_sector": first_directory_sector,
        "transaction_signature": transaction_signature,
        "mini_stream_cutoff": mini_stream_cutoff,
        "first_mini_fat_sector": first_mini_fat_sector,
        "mini_fat_sector_count": mini_fat_sector_count,
        "first_difat_sector": first_difat_sector,
        "difat_sector_count": difat_sector_count,
        "header_difat_entries": header_difat_entries,
        "header_difat_fat_reference_count": observed_header_fat_refs,
        "required_difat_sector_count": required_difat_sectors,
        "header_warnings": header_warnings,
    }


def _safe_metadata_call(compound: Any, method: str, path: list[str]) -> Any:
    try:
        fn = getattr(compound, method, None)
        return fn(path) if callable(fn) else None
    except Exception:
        return None


def _to_datetime(value: Any) -> datetime | None:
    if isinstance(value, datetime):
        return value
    if isinstance(value, tuple) and len(value) >= 6:
        try:
            return datetime(*(int(item or 0) for item in value[:6]))
        except (TypeError, ValueError):
            return None
    return None


def _stream_size(compound: Any, path: list[str]) -> int | None:
    try:
        getter = getattr(compound, "get_size", None)
        value = getter(path) if callable(getter) else None
        return int(value) if value is not None else None
    except Exception:
        return None


def _validate_limit(name: str, value: int | None) -> None:
    if value is not None and (not isinstance(value, int) or value < 0):
        raise ValueError(f"{name} must be a non-negative integer or None")



_DIRECTORY_ENTRY_STRUCT = "<64sHBBIII16sIQQIII"
_DIRECTORY_ENTRY_SIZE = struct.calcsize(_DIRECTORY_ENTRY_STRUCT)
_DIRECTORY_ENTRY_TYPES = {0: "empty", 1: "storage", 2: "stream", 5: "root"}
_DIRECTORY_ENTRY_COLORS = {0: "red", 1: "black"}
_NOSTREAM = 0xFFFFFFFF


def _directory_path_index(compound: Any) -> dict[int, tuple[str, ...]]:
    """Map olefile's reachable Directory SIDs to their canonical paths."""
    result: dict[int, tuple[str, ...]] = {}
    root = getattr(compound, "root", None)
    if root is None:
        return result
    root_sid = getattr(root, "sid", None)
    if isinstance(root_sid, int):
        result[root_sid] = ()
    visited: set[int] = set()

    def visit(storage: Any, parent: tuple[str, ...]) -> None:
        for child in getattr(storage, "kids", None) or ():
            sid = getattr(child, "sid", None)
            if isinstance(sid, int):
                if sid in visited:
                    continue
                visited.add(sid)
            name = getattr(child, "name", None)
            if isinstance(name, bytes):
                name = name.decode("utf-8", errors="replace")
            if not isinstance(name, str):
                continue
            path = parent + (name,)
            if isinstance(sid, int):
                result[sid] = path
            if getattr(child, "entry_type", None) == 1:
                visit(child, path)
    visit(root, ())
    return result



_ENDOFCHAIN = 0xFFFFFFFE
_FREESECT = 0xFFFFFFFF
_FATSECT = 0xFFFFFFFD
_DIFSECT = 0xFFFFFFFC
_MAXREGSECT = 0xFFFFFFFA


def _walk_sector_chain(start_sector: int, size: int, table: Any,
                       sector_size: int) -> tuple[tuple[int, ...], int, str]:
    """Walk a decoded FAT/MiniFAT chain with bounds and cycle detection."""
    if sector_size <= 0:
        return (), 0, "invalid_sector_size"
    expected = (size + sector_size - 1) // sector_size if size else 0
    if size == 0:
        if start_sector in (_ENDOFCHAIN, _FREESECT):
            return (), expected, "empty"
        return (), expected, "empty_stream_has_start_sector"
    if table is None:
        return (), expected, "allocation_table_unavailable"

    try:
        table_length = len(table)
    except TypeError:
        return (), expected, "allocation_table_unavailable"

    chain: list[int] = []
    visited: set[int] = set()
    current = int(start_sector) & 0xFFFFFFFF
    while True:
        if current == _ENDOFCHAIN:
            break
        if current in (_FREESECT, _FATSECT, _DIFSECT):
            return tuple(chain), expected, "special_sector_marker"
        if current >= _MAXREGSECT:
            return tuple(chain), expected, "reserved_sector_marker"
        if current >= table_length:
            return tuple(chain), expected, "sector_id_out_of_range"
        if current in visited:
            return tuple(chain), expected, "sector_chain_cycle"
        visited.add(current)
        chain.append(current)
        # A valid chain cannot contain more distinct members than its table.
        if len(chain) > table_length:
            return tuple(chain), expected, "sector_chain_step_limit"
        current = int(table[current]) & 0xFFFFFFFF

    if len(chain) < expected:
        status = "chain_shorter_than_declared"
    elif len(chain) > expected:
        status = "chain_longer_than_declared"
    else:
        status = "complete"
    return tuple(chain), expected, status


def _chain_file_offsets(
    chain: tuple[int, ...],
    kind: str,
    *,
    sector_size: int,
    mini_sector_size: int,
    raw_size: int,
    root_chain: tuple[int, ...] = (),
    root_chain_status: str = "allocation_table_unavailable",
) -> tuple[tuple[int | None, ...], str]:
    """Map FAT or MiniFAT sector IDs to byte offsets in the original file."""
    if not chain:
        return (), "not_applicable"
    offsets: list[int | None] = []
    mapping_status = "mapped"
    if kind == "fat":
        for sector_id in chain:
            offset = (sector_id + 1) * sector_size
            if offset < 0 or offset + sector_size > raw_size:
                offsets.append(None)
                mapping_status = "sector_offset_out_of_bounds"
            else:
                offsets.append(offset)
        return tuple(offsets), mapping_status

    if mini_sector_size <= 0 or sector_size % mini_sector_size:
        return tuple(None for _ in chain), "invalid_mini_sector_geometry"
    sectors_per_root_sector = sector_size // mini_sector_size
    for mini_sector_id in chain:
        root_index = mini_sector_id // sectors_per_root_sector
        if root_index >= len(root_chain):
            offsets.append(None)
            mapping_status = "mini_sector_outside_root_stream"
            continue
        root_sector_id = root_chain[root_index]
        within_sector = (mini_sector_id % sectors_per_root_sector) * mini_sector_size
        offset = (root_sector_id + 1) * sector_size + within_sector
        if offset < 0 or offset + mini_sector_size > raw_size:
            offsets.append(None)
            mapping_status = "sector_offset_out_of_bounds"
        else:
            offsets.append(offset)
    if mapping_status == "mapped" and root_chain_status not in ("complete", "chain_longer_than_declared"):
        mapping_status = "root_mini_stream_chain_incomplete"
    return tuple(offsets), mapping_status


def _audit_allocation_ownership(
    records: list[CfbDirectoryEntry],
    compound: Any,
    container_info: dict[str, Any],
    fat: Any,
    mini_fat: Any,
    raw_size: int,
) -> tuple[list[CfbDirectoryEntry], dict[str, Any]]:
    """Detect overlapping FAT/MiniFAT allocations, including internal streams."""
    if fat is None:
        return records, {
            "sector_chain_ownership_audit_available": False,
            "sector_chain_ownership_audit_complete": False,
            "sector_chain_overlap_anomaly_count": 0,
            "sector_chain_overlap_anomalies": [],
            "sector_chain_system_chain_count": 0,
            "sector_chain_system_chain_anomalies": [],
            "sector_chain_reserved_sector_anomaly_count": 0,
            "sector_chain_reserved_sector_anomalies": [],
            "sector_chain_allocation_table_anomaly_count": 0,
            "sector_chain_allocation_table_anomalies": [],
            "sector_chain_orphan_allocated_fat_sector_count": 0,
            "sector_chain_orphan_allocated_fat_sectors": [],
            "sector_chain_orphan_allocated_mini_sector_count": 0,
            "sector_chain_orphan_allocated_mini_sectors": [],
            "sector_chain_allocation_coverage_anomalies": [],
            "physical_sector_count": 0,
            "fat_sector_count_declared": int(container_info.get("fat_sector_count", 0)),
            "fat_sector_count_observed": 0,
            "difat_sector_count_declared": int(container_info.get("difat_sector_count", 0)),
            "difat_sector_count_observed": 0,
            "sector_chain_ownership_anomalies": [],
            "sector_chain_ownership_anomaly_count": 0,
            "fat_reserved_sector_count": 0,
            "difat_reserved_sector_count": 0,
        }

    owners_by_unit: dict[tuple[str, int], list[dict[str, Any]]] = {}

    def register(kind: str, chain: tuple[int, ...], owner: dict[str, Any]) -> None:
        for sector_id in chain:
            owners_by_unit.setdefault((kind, sector_id), []).append(owner)

    for item in records:
        if item.sector_chain_kind is None:
            continue
        register(item.sector_chain_kind, item.sector_chain, {
            "owner_type": "directory_entry",
            "directory_id": item.directory_id,
            "path": list(item.path) if item.path is not None else None,
        })

    sector_size = int(container_info.get("sector_size", 0))
    system_anomalies: list[dict[str, Any]] = []
    system_chain_count = 0
    system_metadata_complete = True

    directory_fp = getattr(compound, "directory_fp", None)
    directory_size = getattr(directory_fp, "size", None)
    first_dir_sector = getattr(compound, "first_dir_sector", None)
    if isinstance(first_dir_sector, int) and isinstance(directory_size, int) and directory_size >= 0:
        directory_chain, expected, status = _walk_sector_chain(
            first_dir_sector, directory_size, fat, sector_size
        )
        register("fat", directory_chain, {
            "owner_type": "directory_stream",
            "directory_id": None,
            "path": None,
        })
        system_chain_count += 1
        if status not in ("complete", "empty", "chain_longer_than_declared"):
            system_anomalies.append({
                "owner_type": "directory_stream",
                "chain_status": status,
                "allocated_count": len(directory_chain),
                "expected_count": expected,
            })
        if int(container_info.get("major_version", 3)) == 4:
            declared_directory_sectors = int(
                container_info.get("directory_sector_count", 0)
            )
            if len(directory_chain) != declared_directory_sectors:
                system_anomalies.append({
                    "owner_type": "directory_stream",
                    "code": "v4_directory_sector_count_mismatch",
                    "declared_count": declared_directory_sectors,
                    "observed_count": len(directory_chain),
                })
    else:
        system_metadata_complete = False

    mini_fat_sector_count = int(container_info.get("mini_fat_sector_count", 0))
    if mini_fat_sector_count:
        first_mini_fat_sector = getattr(
            compound, "minifatsect",
            getattr(compound, "first_mini_fat_sector", None),
        )
        if isinstance(first_mini_fat_sector, int):
            mini_fat_size = mini_fat_sector_count * sector_size
            mini_fat_chain, expected, status = _walk_sector_chain(
                first_mini_fat_sector, mini_fat_size, fat, sector_size
            )
            register("fat", mini_fat_chain, {
                "owner_type": "mini_fat_table",
                "directory_id": None,
                "path": None,
            })
            system_chain_count += 1
            if status not in ("complete", "empty"):
                system_anomalies.append({
                    "owner_type": "mini_fat_table",
                    "chain_status": status,
                    "allocated_count": len(mini_fat_chain),
                    "expected_count": expected,
                })
        else:
            system_metadata_complete = False

    overlap_anomalies: list[dict[str, Any]] = []
    overlap_errors: dict[int, list[str]] = {
        item.directory_id: [] for item in records
    }
    for (kind, sector_id), owners in owners_by_unit.items():
        if len(owners) < 2:
            continue
        system_owner_present = any(
            owner["owner_type"] != "directory_entry" for owner in owners
        )
        code = (
            "overlap_with_system_chain"
            if system_owner_present else "shared_data_sector"
        )
        overlap_anomalies.append({
            "code": code,
            "chain_kind": kind,
            "sector_id": sector_id,
            "owners": owners,
        })
        for owner in owners:
            directory_id = owner.get("directory_id")
            if directory_id is not None:
                overlap_errors[directory_id].append(
                    "{}:{}:{}".format(kind, sector_id, code)
                )

    fat_sector_ids = {
        index for index, value in enumerate(fat)
        if (int(value) & 0xFFFFFFFF) == _FATSECT
    }
    difat_sector_ids = {
        index for index, value in enumerate(fat)
        if (int(value) & 0xFFFFFFFF) == _DIFSECT
    }
    reserved_anomalies: list[dict[str, Any]] = []
    allocation_table_anomalies: list[dict[str, Any]] = []
    declared_fat_count = int(container_info.get("fat_sector_count", 0))
    declared_difat_count = int(container_info.get("difat_sector_count", 0))
    if len(fat_sector_ids) != declared_fat_count:
        allocation_table_anomalies.append({
            "code": "fat_sector_count_mismatch",
            "declared_count": declared_fat_count,
            "observed_count": len(fat_sector_ids),
        })
    if len(difat_sector_ids) != declared_difat_count:
        allocation_table_anomalies.append({
            "code": "difat_sector_count_mismatch",
            "declared_count": declared_difat_count,
            "observed_count": len(difat_sector_ids),
        })
    for item in records:
        if item.sector_chain_kind != "fat":
            continue
        for sector_id in item.sector_chain:
            if sector_id in fat_sector_ids:
                reserved_anomalies.append({
                    "code": "data_chain_references_fat_sector",
                    "directory_id": item.directory_id,
                    "sector_id": sector_id,
                    "path": list(item.path) if item.path is not None else None,
                })
            elif sector_id in difat_sector_ids:
                reserved_anomalies.append({
                    "code": "data_chain_references_difat_sector",
                    "directory_id": item.directory_id,
                    "sector_id": sector_id,
                    "path": list(item.path) if item.path is not None else None,
                })

    header_sector_size = int(container_info.get("header_sector_size", sector_size))
    physical_sector_count = (
        max(0, raw_size - header_sector_size) // sector_size
        if sector_size > 0 else 0
    )
    fat_owned = {
        sector_id for (kind, sector_id) in owners_by_unit if kind == "fat"
    }
    orphan_fat_sectors = []
    for sector_id in range(min(physical_sector_count, len(fat))):
        value = int(fat[sector_id]) & 0xFFFFFFFF
        if value in (_FREESECT, _FATSECT, _DIFSECT):
            continue
        if sector_id not in fat_owned:
            orphan_fat_sectors.append(sector_id)

    root_entry = next((item for item in records if item.entry_type == 5), None)
    mini_sector_size = int(container_info.get("mini_sector_size", 64))
    root_mini_capacity = (
        (root_entry.stream_size + mini_sector_size - 1) // mini_sector_size
        if root_entry is not None and mini_sector_size > 0 else 0
    )
    mini_owned = {
        sector_id for (kind, sector_id) in owners_by_unit if kind == "minifat"
    }
    orphan_mini_sectors = []
    if mini_fat is not None:
        for sector_id in range(min(root_mini_capacity, len(mini_fat))):
            value = int(mini_fat[sector_id]) & 0xFFFFFFFF
            if value == _FREESECT:
                continue
            if sector_id not in mini_owned:
                orphan_mini_sectors.append(sector_id)

    allocation_coverage_anomalies: list[dict[str, Any]] = []
    if physical_sector_count > len(fat):
        allocation_coverage_anomalies.append({
            "code": "fat_table_does_not_cover_all_physical_sectors",
            "physical_sector_count": physical_sector_count,
            "fat_entry_count": len(fat),
        })
    orphan_allocation_anomalies = (
        [{"code": "orphan_allocated_fat_sector", "sector_id": sector_id}
         for sector_id in orphan_fat_sectors]
        + [{"code": "orphan_allocated_mini_sector", "sector_id": sector_id}
           for sector_id in orphan_mini_sectors]
    )

    enriched = [
        replace(
            item,
            sector_chain_overlap_errors=tuple(
                overlap_errors.get(item.directory_id, ())
            ),
        )
        for item in records
    ]
    all_record_chains_complete = all(
        item.sector_chain_status in ("complete", "empty", "chain_longer_than_declared")
        and item.sector_chain_mapping_status in ("mapped", "not_applicable")
        for item in records if item.sector_chain_kind is not None
    )
    ownership_complete = (
        system_metadata_complete
        and not system_anomalies
        and all_record_chains_complete
        and not overlap_anomalies
        and not reserved_anomalies
        and not allocation_table_anomalies
        and not allocation_coverage_anomalies
        and not orphan_allocation_anomalies
    )
    all_anomalies = (
        system_anomalies + overlap_anomalies + reserved_anomalies
        + allocation_table_anomalies + allocation_coverage_anomalies
        + orphan_allocation_anomalies
    )
    return enriched, {
        "sector_chain_ownership_audit_available": True,
        "sector_chain_ownership_audit_complete": ownership_complete,
        "sector_chain_overlap_anomaly_count": len(overlap_anomalies),
        "sector_chain_overlap_anomalies": overlap_anomalies,
        "sector_chain_system_chain_count": system_chain_count,
        "sector_chain_system_chain_anomalies": system_anomalies,
        "sector_chain_reserved_sector_anomaly_count": len(reserved_anomalies),
        "sector_chain_reserved_sector_anomalies": reserved_anomalies,
        "sector_chain_allocation_table_anomaly_count": len(allocation_table_anomalies),
        "sector_chain_allocation_table_anomalies": allocation_table_anomalies,
        "sector_chain_orphan_allocated_fat_sector_count": len(orphan_fat_sectors),
        "sector_chain_orphan_allocated_fat_sectors": orphan_fat_sectors,
        "sector_chain_orphan_allocated_mini_sector_count": len(orphan_mini_sectors),
        "sector_chain_orphan_allocated_mini_sectors": orphan_mini_sectors,
        "sector_chain_allocation_coverage_anomalies": allocation_coverage_anomalies,
        "physical_sector_count": physical_sector_count,
        "fat_sector_count_declared": declared_fat_count,
        "fat_sector_count_observed": len(fat_sector_ids),
        "difat_sector_count_declared": declared_difat_count,
        "difat_sector_count_observed": len(difat_sector_ids),
        "fat_reserved_sector_count": len(fat_sector_ids),
        "difat_reserved_sector_count": len(difat_sector_ids),
        "sector_chain_ownership_anomalies": all_anomalies,
        "sector_chain_ownership_anomaly_count": len(all_anomalies),
    }


def _attach_sector_chains(
    records: list[CfbDirectoryEntry],
    compound: Any,
    container_info: dict[str, Any],
    raw_size: int,
) -> tuple[list[CfbDirectoryEntry], dict[str, Any]]:
    """Add bounded physical allocation-chain details using olefile's tables."""
    fat = getattr(compound, "fat", None)
    mini_fat = getattr(compound, "minifat", None)
    mini_fat_load_error = None
    if mini_fat is None and int(container_info.get("mini_fat_sector_count", 0)) > 0:
        loader = getattr(compound, "loadminifat", None)
        if callable(loader):
            try:
                loader()
                mini_fat = getattr(compound, "minifat", None)
            except Exception as exc:
                mini_fat_load_error = str(exc)

    sector_size = int(container_info.get("sector_size", 0))
    mini_sector_size = int(container_info.get("mini_sector_size", 0))
    mini_cutoff = int(container_info.get("mini_stream_cutoff", 4096))
    root_entry = next((item for item in records if item.entry_type == 5), None)

    def allocation_for(item: CfbDirectoryEntry):
        if item.entry_type == 5:
            return "fat", False, fat, sector_size
        if item.entry_type == 2:
            is_mini = 0 < item.stream_size < mini_cutoff
            if is_mini:
                return "minifat", True, mini_fat, mini_sector_size
            return "fat", False, fat, sector_size
        return None, False, None, 0

    root_chain: tuple[int, ...] = ()
    root_chain_status = "allocation_table_unavailable"
    root_expected = None
    if root_entry is not None:
        _, _, root_table, root_unit = allocation_for(root_entry)
        root_chain, root_expected, root_chain_status = _walk_sector_chain(
            root_entry.start_sector, root_entry.stream_size, root_table, root_unit
        )

    enriched: list[CfbDirectoryEntry] = []
    for item in records:
        kind, is_mini, table, unit_size = allocation_for(item)
        if kind is None:
            enriched.append(item)
            continue
        chain, expected, chain_status = _walk_sector_chain(
            item.start_sector, item.stream_size, table, unit_size
        )
        offsets, mapping_status = _chain_file_offsets(
            chain, kind,
            sector_size=sector_size,
            mini_sector_size=mini_sector_size,
            raw_size=raw_size,
            root_chain=root_chain,
            root_chain_status=root_chain_status,
        )
        enriched.append(replace(
            item,
            is_mini_stream=is_mini,
            sector_chain_kind=kind,
            sector_chain=chain,
            sector_chain_expected_count=expected,
            sector_chain_file_offsets=offsets,
            sector_chain_status=chain_status,
            sector_chain_mapping_status=mapping_status,
        ))

    enriched, ownership_stats = _audit_allocation_ownership(
        enriched, compound, container_info, fat, mini_fat, raw_size
    )
    applicable = [item for item in enriched if item.sector_chain_kind is not None]
    anomalies = []
    acceptable_chain_statuses = (
        "complete", "empty", "chain_longer_than_declared"
    )
    for item in applicable:
        if item.sector_chain_status not in acceptable_chain_statuses or item.sector_chain_mapping_status not in ("mapped", "not_applicable"):
            anomalies.append({
                "directory_id": item.directory_id,
                "path": list(item.path) if item.path is not None else None,
                "chain_kind": item.sector_chain_kind,
                "chain_status": item.sector_chain_status,
                "mapping_status": item.sector_chain_mapping_status,
                "allocated_count": len(item.sector_chain),
                "expected_count": item.sector_chain_expected_count,
            })
    required_tables_available = fat is not None and (
        not any(item.sector_chain_kind == "minifat" for item in applicable)
        or mini_fat is not None
    )
    combined_anomalies = anomalies + ownership_stats.get(
        "sector_chain_ownership_anomalies", []
    )
    stats = {
        "sector_chain_catalog_available": fat is not None,
        "sector_chain_catalog_complete": (
            required_tables_available
            and not combined_anomalies
            and bool(ownership_stats.get("sector_chain_ownership_audit_complete"))
        ),
        "sector_chain_entry_count": len(applicable),
        "sector_chain_complete_count": sum(
            1 for item in applicable if item.sector_chain_status in acceptable_chain_statuses
        ),
        "sector_chain_overallocated_count": sum(
            1 for item in applicable
            if item.sector_chain_status == "chain_longer_than_declared"
        ),
        "sector_chain_anomaly_count": len(combined_anomalies),
        "sector_chain_anomalies": anomalies + ownership_stats.get(
            "sector_chain_ownership_anomalies", []
        ),
        **ownership_stats,
        "fat_chain_count": sum(1 for item in applicable if item.sector_chain_kind == "fat"),
        "mini_fat_chain_count": sum(1 for item in applicable if item.sector_chain_kind == "minifat"),
        "mini_fat_load_error": mini_fat_load_error,
    }
    return enriched, stats





def _validate_directory_record_semantics(
    records: list[CfbDirectoryEntry],
    major_version: int,
    scan_complete: bool,
) -> tuple[list[CfbDirectoryEntry], dict[str, Any]]:
    """Validate normative Directory-record field rules without discarding bytes."""
    errors_by_id: dict[int, list[str]] = {item.directory_id: [] for item in records}
    anomalies: list[dict[str, Any]] = []
    warnings: list[dict[str, Any]] = []
    root_entries = [item for item in records if item.entry_type == 5]
    nonzero_v3_high_size_count = 0

    def add(item: CfbDirectoryEntry, field: str, code: str, value: Any = None) -> None:
        message = "{}:{}".format(field, code)
        if message not in errors_by_id[item.directory_id]:
            errors_by_id[item.directory_id].append(message)
        anomalies.append({
            "directory_id": item.directory_id,
            "field": field,
            "code": code,
            "value": value,
        })

    def warn(item: CfbDirectoryEntry, field: str, code: str, value: Any = None) -> None:
        warnings.append({
            "directory_id": item.directory_id,
            "field": field,
            "code": code,
            "value": value,
        })

    for item in records:
        if item.entry_type == 0:
            # MS-CFB requires an unallocated record to be zero-filled except
            # for its three NOSTREAM pointers. The raw 128 bytes are retained.
            invalid_fields = []
            if any(item.raw_name):
                invalid_fields.append("name")
            if item.name_length != 0:
                invalid_fields.append("name_length")
            if item.color != 0:
                invalid_fields.append("color")
            if item.clsid is not None:
                invalid_fields.append("clsid")
            if item.state_bits != 0:
                invalid_fields.append("state_bits")
            if item.created_filetime is not None or item.modified_filetime is not None:
                invalid_fields.append("timestamps")
            if item.start_sector != 0:
                invalid_fields.append("start_sector")
            if item.stream_size_low != 0 or item.stream_size_high != 0:
                invalid_fields.append("stream_size")
            if (item.left_sibling_id is not None or
                    item.right_sibling_id is not None or
                    item.child_id is not None):
                invalid_fields.append("pointers")
            for field in invalid_fields:
                add(item, field, "nonzero_field_in_unallocated_entry")
            continue

        if item.entry_type not in (1, 2, 5):
            add(item, "entry_type", "invalid_object_type", item.entry_type)
            continue

        if item.name_length < 2 or item.name_length > 64 or item.name_length % 2:
            add(item, "name_length", "invalid_utf16_name_length", item.name_length)
        elif item.raw_name[item.name_length - 2:item.name_length] != bytes((0, 0)):
            add(item, "name", "missing_utf16_terminator")
        if item.name is None:
            add(item, "name", "name_not_decoded")
        else:
            for illegal in ("/", chr(92), ":", "!"):
                if illegal in item.name:
                    add(item, "name", "contains_illegal_character", illegal)
            if chr(0) in item.name:
                add(item, "name", "contains_embedded_null")

        if item.color not in (0, 1):
            add(item, "color", "invalid_color_flag", item.color)

        if item.entry_type == 1:
            if item.start_sector != 0:
                add(item, "start_sector", "storage_start_sector_must_be_zero", item.start_sector)
            if item.stream_size_low != 0 or item.stream_size_high != 0:
                add(item, "stream_size", "storage_size_must_be_zero", item.stream_size)
        elif item.entry_type == 2:
            if item.clsid is not None:
                add(item, "clsid", "stream_clsid_must_be_zero", item.clsid)
            if item.created_filetime is not None:
                add(item, "created_filetime", "stream_creation_time_must_be_zero", item.created_filetime)
            if item.modified_filetime is not None:
                add(item, "modified_filetime", "stream_modified_time_must_be_zero", item.modified_filetime)
            if item.state_bits != 0:
                warn(item, "state_bits", "stream_state_bits_should_be_zero", item.state_bits)
            if item.child_id is not None:
                add(item, "child_id", "stream_child_must_be_nostream", item.child_id)

        if item.entry_type == 5:
            if item.directory_id != 0:
                add(item, "directory_id", "root_entry_must_have_id_zero", item.directory_id)
            if item.name != "Root Entry":
                add(item, "name", "root_entry_name_must_be_root_entry", item.name)
            if item.left_sibling_id is not None or item.right_sibling_id is not None:
                add(item, "sibling_ids", "root_entry_must_not_have_siblings")
            if item.created_filetime is not None:
                add(item, "created_filetime", "root_creation_time_must_be_zero", item.created_filetime)

        if major_version == 3 and item.entry_type in (2, 5):
            if item.stream_size_low > 0x80000000:
                add(item, "stream_size", "v3_stream_size_exceeds_2gib_limit",
                    item.stream_size_low)
            if item.stream_size_high != 0:
                nonzero_v3_high_size_count += 1
                warn(item, "stream_size_high",
                     "legacy_nonzero_v3_high_dword_ignored_for_compatibility",
                     item.stream_size_high)

    for item in root_entries:
        if item.directory_id != 0:
            add(item, "directory_id", "root_entry_must_be_directory_id_zero", item.directory_id)
    if len(root_entries) > 1:
        for item in root_entries[1:]:
            add(item, "entry_type", "multiple_root_entries")
    if scan_complete and len(root_entries) != 1:
        anomalies.append({
            "directory_id": 0 if records else None,
            "field": "entry_type",
            "code": "root_entry_count_must_be_one",
            "value": len(root_entries),
        })
        if records and not root_entries:
            errors_by_id.setdefault(0, []).append("entry_type:root_entry_missing")

    enriched = [
        replace(item, validation_errors=tuple(errors_by_id.get(item.directory_id, ())))
        for item in records
    ]
    stats = {
        "directory_record_validation_available": True,
        "directory_record_validation_complete": scan_complete,
        "directory_record_validation_anomaly_count": len(anomalies),
        "directory_record_validation_anomalies": anomalies,
        "directory_record_semantically_valid": scan_complete and len(anomalies) == 0,
        "directory_record_validation_warning_count": len(warnings),
        "directory_record_validation_warnings": warnings,
        "directory_v3_nonzero_size_high_dword_count": nonzero_v3_high_size_count,
    }
    return enriched, stats



def _directory_name_sort_key(
    item: CfbDirectoryEntry,
) -> tuple[int, tuple[int, ...]] | None:
    """Return the MS-CFB sibling-tree key, or None when simple casing is unknown."""
    if item.name is None or item.name_length < 2 or item.name_length > 64 or item.name_length % 2:
        return None
    if item.raw_name[item.name_length - 2:item.name_length] != bytes((0, 0)):
        return None
    name_bytes = item.raw_name[:item.name_length - 2]
    if len(name_bytes) % 2:
        return None
    upper_units: list[int] = []
    for offset in range(0, len(name_bytes), 2):
        unit = int.from_bytes(name_bytes[offset:offset + 2], "little")
        # MS-CFB explicitly leaves each UTF-16 surrogate code point unchanged.
        if 0xD800 <= unit <= 0xDFFF:
            upper_units.append(unit)
            continue
        upper = chr(unit).upper()
        # str.upper() applies full mappings. If it expands to multiple code
        # points, the exact Unicode simple-uppercase mapping is not knowable
        # from Python's full-case API, so mark this comparison unresolved.
        if len(upper) != 1 or ord(upper) > 0xFFFF:
            return None
        upper_units.append(ord(upper))
    return item.name_length, tuple(upper_units)


def _audit_directory_links(
    records: list[CfbDirectoryEntry],
    total_slots: int | None,
    truncated: bool,
) -> tuple[list[CfbDirectoryEntry], dict[str, Any]]:
    """Validate Directory pointers and red-black trees rooted at storages.

    The audit only inspects bounded, already-read 128-byte records. It never
    follows a pointer outside the scanned inventory, and treats references
    into a deliberately truncated tail as unresolved rather than invalid.
    """
    by_id = {item.directory_id: item for item in records}
    errors_by_id: dict[int, list[str]] = {item.directory_id: [] for item in records}
    anomalies: list[dict[str, Any]] = []
    tree_anomalies: list[dict[str, Any]] = []
    unresolved_references = 0
    incoming: dict[int, list[tuple[int, str]]] = {}
    adjacency: dict[int, list[tuple[int, str]]] = {item.directory_id: [] for item in records}

    def add_anomaly(source_id: int, field: str, target_id: int | None, code: str) -> None:
        message = "{}:{}".format(field, code)
        if message not in errors_by_id.get(source_id, []):
            errors_by_id.setdefault(source_id, []).append(message)
        anomalies.append({
            "directory_id": source_id,
            "field": field,
            "target_directory_id": target_id,
            "code": code,
        })

    def add_tree_anomaly(owner_id: int, source_id: int, field: str,
                         target_id: int | None, code: str) -> None:
        tree_anomalies.append({
            "owner_directory_id": owner_id,
            "directory_id": source_id,
            "field": field,
            "target_directory_id": target_id,
            "code": code,
        })
        add_anomaly(source_id, field, target_id, code)

    audit_complete = not truncated
    for item in records:
        if item.entry_type == 0:
            continue
        pointers = (
            ("left_sibling_id", item.left_sibling_id),
            ("right_sibling_id", item.right_sibling_id),
            ("child_id", item.child_id),
        )
        if item.child_id is not None and item.entry_type not in (1, 5):
            add_anomaly(item.directory_id, "child_id", item.child_id,
                        "child_pointer_on_non_storage")
        for field, target_id in pointers:
            if target_id is None:
                continue
            if target_id == item.directory_id:
                add_anomaly(item.directory_id, field, target_id, "self_reference")
                continue
            upper_bound = total_slots if total_slots is not None else len(records)
            if target_id >= upper_bound:
                add_anomaly(item.directory_id, field, target_id, "target_out_of_range")
                continue
            target = by_id.get(target_id)
            if target is None:
                if truncated and total_slots is not None and target_id < total_slots:
                    unresolved_references += 1
                    audit_complete = False
                else:
                    add_anomaly(item.directory_id, field, target_id, "target_not_present")
                continue
            if target.entry_type == 0:
                add_anomaly(item.directory_id, field, target_id, "target_is_empty_entry")
                continue
            if field in ("left_sibling_id", "right_sibling_id") and target.entry_type == 5:
                add_anomaly(item.directory_id, field, target_id, "root_entry_in_sibling_tree")
                continue
            adjacency[item.directory_id].append((target_id, field))
            incoming.setdefault(target_id, []).append((item.directory_id, field))

    for target_id, sources in incoming.items():
        if len(sources) > 1:
            for source_id, field in sources:
                add_anomaly(source_id, field, target_id, "multiple_incoming_references")

    # Iterative graph traversal avoids Python recursion limits on hostile trees.
    graph_state: dict[int, int] = {}
    for start_id in adjacency:
        if graph_state.get(start_id, 0) != 0:
            continue
        stack: list[tuple[int, bool]] = [(start_id, False)]
        while stack:
            current_id, exiting = stack.pop()
            if exiting:
                graph_state[current_id] = 2
                continue
            if graph_state.get(current_id, 0) != 0:
                continue
            graph_state[current_id] = 1
            stack.append((current_id, True))
            for target_id, field in reversed(adjacency.get(current_id, [])):
                target_state = graph_state.get(target_id, 0)
                if target_state == 1:
                    add_anomaly(current_id, field, target_id, "link_cycle")
                elif target_state == 0:
                    stack.append((target_id, False))

    tree_count = 0
    name_order_unresolved_ids: set[int] = set()
    globally_audited_tree_nodes: set[int] = set()
    for owner in records:
        if owner.entry_type not in (1, 5) or owner.child_id is None:
            continue
        tree_count += 1
        root_id = owner.child_id
        root = by_id.get(root_id)
        if root is None or root.entry_type == 0:
            continue
        if root_id in globally_audited_tree_nodes:
            add_tree_anomaly(owner.directory_id, root_id, "child_id", root_id,
                             "shared_tree_root")
            continue
        if root.color != 1:
            add_tree_anomaly(owner.directory_id, root_id, "color", None,
                             "tree_root_not_black")

        local_state: dict[int, int] = {}
        black_height: dict[int, int | None] = {}
        stack2: list[tuple[
            int, bool, bool,
            tuple[int, tuple[int, ...]] | None,
            tuple[int, tuple[int, ...]] | None,
        ]] = [(root_id, False, False, None, None)]
        while stack2:
            current_id, exiting, parent_is_red, lower_bound, upper_bound = stack2.pop()
            node = by_id.get(current_id)
            if node is None or node.entry_type == 0:
                continue
            if exiting:
                left_height = (
                    1 if node.left_sibling_id is None
                    else black_height.get(node.left_sibling_id)
                )
                right_height = (
                    1 if node.right_sibling_id is None
                    else black_height.get(node.right_sibling_id)
                )
                if left_height is not None and right_height is not None:
                    if left_height != right_height:
                        add_tree_anomaly(owner.directory_id, current_id,
                                         "black_height", None,
                                         "unequal_black_height")
                    black_height[current_id] = max(left_height, right_height) + (
                        1 if node.color == 1 else 0
                    )
                else:
                    black_height[current_id] = None
                local_state[current_id] = 2
                continue

            current_state = local_state.get(current_id, 0)
            if current_state == 1:
                add_tree_anomaly(owner.directory_id, current_id, "tree", current_id,
                                 "tree_cycle")
                continue
            if current_state == 2:
                add_tree_anomaly(owner.directory_id, current_id, "tree", current_id,
                                 "duplicate_tree_reference")
                continue
            if current_id in globally_audited_tree_nodes:
                add_tree_anomaly(owner.directory_id, current_id, "tree", current_id,
                                 "shared_tree_node")
                continue
            globally_audited_tree_nodes.add(current_id)
            local_state[current_id] = 1
            sort_key = _directory_name_sort_key(node)
            if sort_key is None:
                name_order_unresolved_ids.add(current_id)
            else:
                if lower_bound is not None and not lower_bound < sort_key:
                    code = "duplicate_sibling_name" if lower_bound == sort_key else "name_not_greater_than_lower_bound"
                    add_tree_anomaly(owner.directory_id, current_id, "name_order", None, code)
                if upper_bound is not None and not sort_key < upper_bound:
                    code = "duplicate_sibling_name" if upper_bound == sort_key else "name_not_less_than_upper_bound"
                    add_tree_anomaly(owner.directory_id, current_id, "name_order", None, code)
            if node.color not in (0, 1):
                add_tree_anomaly(owner.directory_id, current_id, "color", None,
                                 "invalid_tree_color")
            if parent_is_red and node.color == 0:
                add_tree_anomaly(owner.directory_id, current_id, "color", None,
                                 "red_node_has_red_child")
            stack2.append((current_id, True, parent_is_red, lower_bound, upper_bound))
            is_red = node.color == 0
            if node.right_sibling_id is not None and node.right_sibling_id in by_id:
                child = by_id[node.right_sibling_id]
                if child.entry_type != 0:
                    stack2.append((
                        node.right_sibling_id, False, is_red,
                        sort_key if sort_key is not None else lower_bound,
                        upper_bound,
                    ))
            if node.left_sibling_id is not None and node.left_sibling_id in by_id:
                child = by_id[node.left_sibling_id]
                if child.entry_type != 0:
                    stack2.append((
                        node.left_sibling_id, False, is_red,
                        lower_bound,
                        sort_key if sort_key is not None else upper_bound,
                    ))

    enriched = [
        replace(item, link_errors=tuple(errors_by_id.get(item.directory_id, ())))
        for item in records
    ]
    stats = {
        "directory_link_audit_available": True,
        "directory_link_audit_complete": audit_complete and unresolved_references == 0,
        "directory_link_unresolved_reference_count": unresolved_references,
        "directory_link_anomaly_count": len(anomalies),
        "directory_link_anomalies": anomalies,
        "directory_link_graph_valid": len(anomalies) == 0,
        "directory_tree_count": tree_count,
        "directory_tree_validation_complete": audit_complete and unresolved_references == 0,
        "directory_tree_anomaly_count": len(tree_anomalies),
        "directory_tree_anomalies": tree_anomalies,
        "directory_tree_name_order_unresolved_count": len(name_order_unresolved_ids),
        "directory_tree_name_order_complete": (
            audit_complete and unresolved_references == 0 and not name_order_unresolved_ids
        ),
        "directory_tree_valid": (
            audit_complete and unresolved_references == 0
            and not name_order_unresolved_ids
            and len(tree_anomalies) == 0
        ),
    }
    return enriched, stats


def _read_directory_entries(compound: Any, container_info: dict[str, Any],
                            raw_size: int, max_directory_entries: int | None
                            ) -> tuple[list[CfbDirectoryEntry], dict[str, Any]]:
    """Read raw 128-byte Directory records exposed by olefile.

    Directory records are decoded here; allocation-chain auditing walks only
    the FAT/MiniFAT arrays already decoded by olefile. This code does not read
    or decode allocation-table sectors independently.
    """
    directory_fp = getattr(compound, "directory_fp", None)
    if directory_fp is None or not all(callable(getattr(directory_fp, m, None))
                                       for m in ("read", "seek")):
        return [], {
            "directory_entry_catalog_available": False,
            "directory_entry_catalog_complete": False,
            "directory_entry_count": 0,
            "directory_entry_count_total": None,
            "directory_entry_referenced_count": 0,
            "directory_entry_orphan_count": 0,
            "unreferenced_directory_entry_ids": [],
            "directory_entry_parse_errors": [],
            "directory_entry_catalog_error": "olefile does not expose the raw Directory stream",
            "directory_entry_catalog_truncated": False,
            "directory_path_index_available": False,
            "directory_record_validation_available": False,
            "directory_record_validation_complete": False,
            "directory_record_validation_anomaly_count": 0,
            "directory_record_validation_anomalies": [],
            "directory_record_semantically_valid": False,
            "directory_record_validation_warning_count": 0,
            "directory_record_validation_warnings": [],
            "directory_v3_nonzero_size_high_dword_count": 0,
            "directory_link_audit_available": False,
            "directory_link_audit_complete": False,
            "directory_link_unresolved_reference_count": 0,
            "directory_link_anomaly_count": 0,
            "directory_link_anomalies": [],
            "directory_link_graph_valid": False,
            "directory_tree_count": 0,
            "directory_tree_validation_complete": False,
            "directory_tree_anomaly_count": 0,
            "directory_tree_anomalies": [],
            "directory_tree_name_order_unresolved_count": 0,
            "directory_tree_name_order_complete": False,
            "directory_tree_valid": False,
            "sector_chain_catalog_available": False,
            "sector_chain_catalog_complete": False,
            "sector_chain_entry_count": 0,
            "sector_chain_complete_count": 0,
            "sector_chain_overallocated_count": 0,
            "sector_chain_anomaly_count": 0,
            "sector_chain_anomalies": [],
            "sector_chain_overlap_anomaly_count": 0,
            "sector_chain_overlap_anomalies": [],
            "sector_chain_ownership_audit_available": False,
            "sector_chain_ownership_audit_complete": False,
            "sector_chain_system_chain_count": 0,
            "sector_chain_system_chain_anomalies": [],
            "sector_chain_reserved_sector_anomaly_count": 0,
            "sector_chain_reserved_sector_anomalies": [],
            "sector_chain_allocation_table_anomaly_count": 0,
            "sector_chain_allocation_table_anomalies": [],
            "sector_chain_orphan_allocated_fat_sector_count": 0,
            "sector_chain_orphan_allocated_fat_sectors": [],
            "sector_chain_orphan_allocated_mini_sector_count": 0,
            "sector_chain_orphan_allocated_mini_sectors": [],
            "sector_chain_allocation_coverage_anomalies": [],
            "physical_sector_count": 0,
            "fat_sector_count_declared": 0,
            "fat_sector_count_observed": 0,
            "difat_sector_count_declared": 0,
            "difat_sector_count_observed": 0,
            "sector_chain_ownership_anomalies": [],
            "sector_chain_ownership_anomaly_count": 0,
            "fat_reserved_sector_count": 0,
            "difat_reserved_sector_count": 0,
            "fat_chain_count": 0,
            "mini_fat_chain_count": 0,
            "mini_fat_load_error": None,
        }

    original_position = None
    try:
        if callable(getattr(directory_fp, "tell", None)):
            original_position = directory_fp.tell()
    except Exception:
        pass

    read_error = None
    try:
        declared_size = getattr(directory_fp, "size", None)
        if not isinstance(declared_size, int) or declared_size < 0:
            declared_size = None
        if declared_size is None:
            try:
                directory_fp.seek(0, 2)
                declared_size = int(directory_fp.tell())
            except Exception:
                declared_size = None
        directory_fp.seek(0)
        if declared_size is not None:
            total_slots = declared_size // _DIRECTORY_ENTRY_SIZE
            slot_count = min(total_slots, max_directory_entries) if max_directory_entries is not None else total_slots
            raw_directory = directory_fp.read(slot_count * _DIRECTORY_ENTRY_SIZE)
            truncated = max_directory_entries is not None and total_slots > max_directory_entries
            trailing_bytes = declared_size % _DIRECTORY_ENTRY_SIZE
        else:
            if max_directory_entries is None:
                raw_directory = directory_fp.read()
                truncated = False
            else:
                raw_directory = directory_fp.read(max_directory_entries * _DIRECTORY_ENTRY_SIZE + 1)
                truncated = len(raw_directory) > max_directory_entries * _DIRECTORY_ENTRY_SIZE
                raw_directory = raw_directory[:max_directory_entries * _DIRECTORY_ENTRY_SIZE]
            total_slots = None
            trailing_bytes = 0
    except Exception as exc:
        raw_directory = b""
        truncated = False
        total_slots = None
        trailing_bytes = 0
        read_error = str(exc)
    finally:
        if original_position is not None:
            try:
                directory_fp.seek(original_position)
            except Exception:
                pass

    complete_records = len(raw_directory) // _DIRECTORY_ENTRY_SIZE
    root_object = getattr(compound, "root", None)
    path_index_available = (
        root_object is not None
        and isinstance(getattr(root_object, "sid", None), int)
        and hasattr(root_object, "kids")
    )
    path_by_id = _directory_path_index(compound) if path_index_available else {}
    records: list[CfbDirectoryEntry] = []
    parse_errors: list[str] = []
    major_version = int(container_info.get("major_version", 3))
    for directory_id in range(complete_records):
        offset = directory_id * _DIRECTORY_ENTRY_SIZE
        values = struct.unpack(_DIRECTORY_ENTRY_STRUCT, raw_directory[offset:offset + _DIRECTORY_ENTRY_SIZE])
        (raw_name, name_length, entry_type, color, left_id, right_id, child_id,
         clsid_raw, state_bits, created, modified, start_sector, size_low, size_high) = values
        entry_errors: list[str] = []
        name = None
        if entry_type != 0:
            if name_length < 2 or name_length > 64 or name_length % 2:
                entry_errors.append("invalid UTF-16 name length: {}".format(name_length))
            else:
                name_bytes = raw_name[:name_length - 2]
                if raw_name[name_length - 2:name_length] != b"\x00\x00":
                    entry_errors.append("directory name is not null-terminated")
                try:
                    name = name_bytes.decode("utf-16le", errors="strict")
                except UnicodeDecodeError as exc:
                    name = name_bytes.decode("utf-16le", errors="replace")
                    entry_errors.append("invalid UTF-16 directory name: {}".format(exc))
        if entry_type not in _DIRECTORY_ENTRY_TYPES:
            entry_errors.append("unknown directory entry type: {}".format(entry_type))
        if color not in _DIRECTORY_ENTRY_COLORS:
            entry_errors.append("unknown directory entry color: {}".format(color))
        clsid = None
        if clsid_raw != b"\x00" * 16:
            try:
                clsid = str(uuid.UUID(bytes_le=clsid_raw))
            except ValueError:
                entry_errors.append("invalid CLSID bytes")
        path = path_by_id.get(directory_id)
        stream_size = size_low if major_version == 3 else ((size_high << 32) | size_low)
        if entry_errors:
            parse_errors.append("directory entry {}: {}".format(directory_id, "; ".join(entry_errors)))
        records.append(CfbDirectoryEntry(
            directory_id=directory_id, name=name, raw_name=raw_name,
            name_length=name_length, entry_type=entry_type,
            entry_type_name=_DIRECTORY_ENTRY_TYPES.get(entry_type, "unknown"),
            color=color, color_name=_DIRECTORY_ENTRY_COLORS.get(color),
            left_sibling_id=None if left_id == _NOSTREAM else left_id,
            right_sibling_id=None if right_id == _NOSTREAM else right_id,
            child_id=None if child_id == _NOSTREAM else child_id,
            clsid=clsid, state_bits=state_bits,
            created_filetime=created or None, modified_filetime=modified or None,
            start_sector=start_sector, stream_size=stream_size,
            stream_size_low=size_low, stream_size_high=size_high,
            path=path,
            is_referenced=(path is not None) if path_index_available else None,
            parse_error="; ".join(entry_errors) if entry_errors else None,
        ))

    if len(raw_directory) % _DIRECTORY_ENTRY_SIZE:
        parse_errors.append("Directory stream has incomplete trailing record bytes")
    if trailing_bytes:
        parse_errors.append("Directory stream declares {} trailing bytes".format(trailing_bytes))
    if read_error:
        parse_errors.append("Directory stream read failed: {}".format(read_error))
    scan_complete = (
        not truncated
        and not read_error
        and not trailing_bytes
        and len(raw_directory) % _DIRECTORY_ENTRY_SIZE == 0
        and (total_slots is None or len(records) == total_slots)
    )
    records, record_validation_stats = _validate_directory_record_semantics(
        records, major_version, scan_complete
    )
    records, link_stats = _audit_directory_links(records, total_slots, truncated)
    link_stats["directory_link_audit_complete"] = (
        bool(link_stats.get("directory_link_audit_complete")) and scan_complete
    )
    link_stats["directory_tree_validation_complete"] = (
        bool(link_stats.get("directory_tree_validation_complete")) and scan_complete
    )
    link_stats["directory_tree_name_order_complete"] = (
        bool(link_stats.get("directory_tree_name_order_complete")) and scan_complete
    )
    link_stats["directory_link_graph_valid"] = (
        bool(link_stats.get("directory_link_graph_valid"))
        and link_stats["directory_link_audit_complete"]
    )
    link_stats["directory_tree_valid"] = (
        bool(link_stats.get("directory_tree_valid"))
        and link_stats["directory_tree_validation_complete"]
        and link_stats["directory_tree_name_order_complete"]
    )
    records, chain_stats = _attach_sector_chains(records, compound, container_info, raw_size)
    orphan_ids = [item.directory_id for item in records
                  if item.entry_type != 0 and item.is_referenced is False]
    referenced_count = sum(1 for item in records if item.is_referenced is True)
    complete = scan_complete
    chain_stats["sector_chain_catalog_complete"] = (
        bool(chain_stats.get("sector_chain_catalog_complete")) and complete
    )
    chain_stats["sector_chain_ownership_audit_complete"] = (
        bool(chain_stats.get("sector_chain_ownership_audit_complete")) and complete
    )
    stats = {
        "directory_entry_catalog_available": True,
        "directory_entry_catalog_complete": complete,
        "directory_entry_count": len(records),
        "directory_entry_count_total": total_slots,
        "directory_entry_referenced_count": referenced_count,
        "directory_entry_orphan_count": len(orphan_ids),
        "unreferenced_directory_entry_ids": orphan_ids,
        "directory_entry_parse_errors": parse_errors,
        "directory_entry_catalog_error": read_error,
        "directory_entry_catalog_truncated": truncated,
        "directory_path_index_available": path_index_available,
        **record_validation_stats,
        **link_stats,
        **chain_stats,
    }
    return records, stats



def catalog_cfb(
    compound: Any,
    raw_blob: bytes,
    *,
    container_info: dict[str, Any] | None = None,
    include_stream_blobs: bool = True,
    max_stream_bytes: int | None = None,
    max_total_stream_bytes: int | None = None,
    max_directory_entries: int | None = 100_000,
) -> CfbCatalog:
    """Build a generic catalog from an already-open olefile.OleFileIO handle."""
    _validate_limit("max_stream_bytes", max_stream_bytes)
    _validate_limit("max_total_stream_bytes", max_total_stream_bytes)
    _validate_limit("max_directory_entries", max_directory_entries)
    raw_blob = bytes(raw_blob)
    info = container_info or inspect_cfb_header(raw_blob)
    catalog = CfbCatalog(raw_blob=raw_blob, container_info=dict(info))

    catalog.stream_paths = compound.listdir(streams=True, storages=False)
    catalog.storage_paths = compound.listdir(streams=False, storages=True)

    root_entry = getattr(compound, "root", None)
    root_clsid = getattr(root_entry, "clsid", None) if root_entry is not None else None
    try:
        root_created = _to_datetime(root_entry.getctime()) if root_entry is not None else None
    except Exception:
        root_created = None
    try:
        root_modified = _to_datetime(root_entry.getmtime()) if root_entry is not None else None
    except Exception:
        root_modified = None
    catalog.storage_clsids[()] = root_clsid
    catalog.storages.append(StorageRecord(
        (), clsid=root_clsid, created=root_created, modified=root_modified
    ))
    catalog.metadata["root_storage"] = {
        "clsid": root_clsid, "created": root_created, "modified": root_modified,
    }

    bytes_read = 0
    bytes_skipped = 0
    for path in catalog.stream_paths:
        key = tuple(path)
        known_size = _stream_size(compound, path)
        clsid = _safe_metadata_call(compound, "getclsid", path)
        created = _to_datetime(_safe_metadata_call(compound, "getctime", path))
        modified = _to_datetime(_safe_metadata_call(compound, "getmtime", path))
        skip_reason = None
        skip_status = None
        if max_stream_bytes is not None and known_size is not None and known_size > max_stream_bytes:
            skip_reason = f"stream exceeds max_stream_bytes ({known_size} > {max_stream_bytes})"
            skip_status = "skipped_size_limit"
        elif (
            max_total_stream_bytes is not None and known_size is not None
            and bytes_read + known_size > max_total_stream_bytes
        ):
            skip_reason = (
                "aggregate stream bytes exceed max_total_stream_bytes "
                f"({bytes_read + known_size} > {max_total_stream_bytes})"
            )
            skip_status = "skipped_total_limit"
        if skip_reason is not None:
            size = known_size if known_size is not None else 0
            bytes_skipped += size
            catalog.errors.append(f"stream {'/'.join(path)}: {skip_reason}")
            catalog.streams.append(StreamRecord(
                key, size, parse_error=skip_reason, clsid=clsid,
                created=created, modified=modified, read_status=skip_status,
            ))
            continue

        try:
            remaining_stream = (
                max_stream_bytes if max_stream_bytes is not None else None
            )
            remaining_total = (
                max_total_stream_bytes - bytes_read
                if max_total_stream_bytes is not None else None
            )
            if remaining_total is not None and remaining_total < 0:
                remaining_total = 0
            read_cap = min(
                value for value in (remaining_stream, remaining_total)
                if value is not None
            ) if remaining_stream is not None or remaining_total is not None else None
            handle = compound.openstream(path)
            data = handle.read(read_cap + 1) if read_cap is not None else handle.read()
            size = len(data)
            if max_stream_bytes is not None and size > max_stream_bytes:
                raise ValueError(f"stream exceeds max_stream_bytes ({size} > {max_stream_bytes})")
            if max_total_stream_bytes is not None and bytes_read + size > max_total_stream_bytes:
                raise ValueError(
                    "aggregate stream bytes exceed max_total_stream_bytes "
                    f"({bytes_read + size} > {max_total_stream_bytes})"
                )
            if known_size is not None and size != known_size:
                raise ValueError(
                    f"stream size mismatch: directory declares {known_size} bytes but reader returned {size}"
                )
            catalog.stream_data[key] = data
            bytes_read += size
            catalog.streams.append(StreamRecord(
                key, size, data if include_stream_blobs else None,
                clsid=clsid, created=created, modified=modified,
                sha256=hashlib.sha256(data).hexdigest(), read_status="read",
            ))
        except Exception as exc:
            size = known_size if known_size is not None else 0
            catalog.errors.append(f"stream {'/'.join(path)}: {exc}")
            catalog.streams.append(StreamRecord(
                key, size, parse_error=str(exc), clsid=clsid,
                created=created, modified=modified, read_status="read_error",
            ))

    for path in catalog.storage_paths:
        key = tuple(path)
        clsid = _safe_metadata_call(compound, "getclsid", path)
        catalog.storage_clsids[key] = clsid
        catalog.storages.append(StorageRecord(
            key,
            clsid=clsid,
            created=_to_datetime(_safe_metadata_call(compound, "getctime", path)),
            modified=_to_datetime(_safe_metadata_call(compound, "getmtime", path)),
        ))

    parsing_issues = []
    for item in getattr(compound, "parsing_issues", []) or []:
        try:
            kind, message = item
        except (TypeError, ValueError):
            kind, message = type(item), item
        parsing_issues.append({
            "type": getattr(kind, "__name__", str(kind)),
            "message": str(message),
        })
    catalog.directory_entries, directory_stats = _read_directory_entries(
        compound, catalog.container_info, len(raw_blob), max_directory_entries
    )
    directory_ids_by_path = {item.path: item.directory_id for item in catalog.directory_entries if item.path is not None}
    for stream in catalog.streams:
        stream.directory_id = directory_ids_by_path.get(stream.path)
    for storage in catalog.storages:
        storage.directory_id = directory_ids_by_path.get(storage.path)
    catalog.metadata.update(directory_stats)
    catalog.metadata.update({
        "parsing_issues": parsing_issues,
        "header_validation_available": True,
        "header_validation_complete": True,
        "header_warning_count": len(catalog.container_info.get("header_warnings", ())),
        "header_warnings": list(catalog.container_info.get("header_warnings", ())),
        "stream_count": len(catalog.stream_paths),
        "storage_count": len(catalog.storages),
        "stream_bytes_read": bytes_read,
        "stream_bytes_skipped": bytes_skipped,
        "stream_catalog_complete": True,
        "stream_content_complete": len(catalog.stream_data) == len(catalog.stream_paths),
        "unread_stream_paths": [
            list(item.path) for item in catalog.streams if item.read_status != "read"
        ],
    })
    return catalog


def read_cfb_catalog(
    source: Any,
    *,
    include_stream_blobs: bool = True,
    max_stream_bytes: int | None = None,
    max_total_stream_bytes: int | None = None,
    max_directory_entries: int | None = 100_000,
) -> CfbCatalog:
    """Open a CFB file and return its generic catalog without OLE format parsers.

    The original CFB bytes are always retained in raw_blob. If a resource
    limit is set, the directory entry and declared size of an unread stream are
    still returned with an explicit read_status and parse_error.
    """
    raw = _read_source(source)
    info = inspect_cfb_header(raw)
    try:
        import olefile
    except ImportError as exc:
        raise ImportError("Install olefile to read CFB streams: pip install olefile") from exc
    with olefile.OleFileIO(io.BytesIO(raw)) as compound:
        return catalog_cfb(
            compound, raw, container_info=info,
            include_stream_blobs=include_stream_blobs,
            max_stream_bytes=max_stream_bytes,
            max_total_stream_bytes=max_total_stream_bytes,
            max_directory_entries=max_directory_entries,
        )
