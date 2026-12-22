"""Lossless CFB/OLE reader built on olefile and the public MS-OLEDS layouts."""
from __future__ import annotations

import io
import struct
from datetime import datetime
from typing import Any

from .model import OleEmbeddedObject, OleParseResult, StorageRecord, StreamRecord
from .ole_structures import (
    OleStructureError,
    parse_comp_obj,
    parse_ole10native,
    parse_ole_presentation,
    parse_ole_stream,
)
from .signatures import detect_signature
from .property_sets import parse_property_set_stream

CFB_MAGIC = bytes.fromhex("D0CF11E0A1B11AE1")
_NATIVE_NAMES = {"\x01ole10native", "package"}
_COMP_OBJ = "\x01compobj"
_OLE_STREAM = "\x01ole"


def _cfb_header(raw: bytes) -> dict[str, Any]:
    if len(raw) < 512:
        raise ValueError("CFB header is shorter than 512 bytes")
    minor, major = struct.unpack_from("<HH", raw, 24)
    byte_order, = struct.unpack_from("<H", raw, 28)
    sector_shift, mini_shift = struct.unpack_from("<HH", raw, 30)
    if byte_order != 0xFFFE or sector_shift not in (9, 12) or mini_shift != 6:
        raise ValueError("invalid CFB byte order or sector shifts")
    if major not in (3, 4) or (major == 3 and sector_shift != 9) or (major == 4 and sector_shift != 12):
        raise ValueError("CFB major version and sector size are inconsistent")
    directory_sector_count = struct.unpack_from("<I", raw, 40)[0]
    mini_stream_cutoff = struct.unpack_from("<I", raw, 56)[0]
    if major == 3 and directory_sector_count != 0:
        raise ValueError("CFB v3 directory sector count must be zero")
    if mini_stream_cutoff != 4096:
        raise ValueError("CFB mini stream cutoff must be 4096 bytes")
    if raw[34:40] != b"\x00" * 6:
        raise ValueError("CFB reserved header bytes must be zero")
    return {
        "signature": raw[:8],
        "header_clsid": raw[8:24],
        "minor_version": minor,
        "major_version": major,
        "byte_order": byte_order,
        "sector_size": 1 << sector_shift,
        "mini_sector_size": 1 << mini_shift,
        "directory_sector_count": struct.unpack_from("<I", raw, 40)[0],
        "fat_sector_count": struct.unpack_from("<I", raw, 44)[0],
        "first_directory_sector": struct.unpack_from("<I", raw, 48)[0],
        "transaction_signature": struct.unpack_from("<I", raw, 52)[0],
        "mini_stream_cutoff": struct.unpack_from("<I", raw, 56)[0],
        "first_mini_fat_sector": struct.unpack_from("<I", raw, 60)[0],
        "mini_fat_sector_count": struct.unpack_from("<I", raw, 64)[0],
        "first_difat_sector": struct.unpack_from("<I", raw, 68)[0],
        "difat_sector_count": struct.unpack_from("<I", raw, 72)[0],
    }


def _safe_call(obj: Any, method: str, path: list[str]) -> Any:
    fn = getattr(obj, method, None)
    if fn is None:
        return None
    try:
        return fn(path)
    except Exception:
        return None


def _to_datetime(value: Any) -> datetime | None:
    if isinstance(value, datetime):
        return value
    if isinstance(value, tuple) and len(value) >= 6:
        try:
            parts = tuple(int(x or 0) for x in value[:6])
            return datetime(*parts)
        except (TypeError, ValueError):
            return None
    return None


def _native_with_oletools(data: bytes, *, package: bool, ansi_encoding: str | None) -> dict[str, Any] | None:
    """Use oletools as a compatibility fallback for uncommon native-stream variants."""
    try:
        from oletools.oleobj import OleNativeStream
        parsed = OleNativeStream(data, package=package)
        payload = getattr(parsed, "data", None)
        if payload is None and not getattr(parsed, "is_link", False):
            return None
        def decode_field(value):
            if isinstance(value, bytes):
                if ansi_encoding is None:
                    return None, value
                try:
                    return value.rstrip(b"\x00").decode(ansi_encoding), value
                except (LookupError, UnicodeDecodeError):
                    return None, value
            return (value if isinstance(value, str) else None), None

        filename, filename_raw = decode_field(getattr(parsed, "filename", None))
        source_path, source_raw = decode_field(getattr(parsed, "src_path", None))
        temp_path, temp_raw = decode_field(getattr(parsed, "temp_path", None))
        return {
            "filename": filename, "filename_raw": filename_raw,
            "source_path": source_path, "source_path_raw": source_raw,
            "temp_path": temp_path, "temp_path_raw": temp_raw,
            "actual_size": getattr(parsed, "actual_size", len(payload)),
            "payload": bytes(payload) if payload is not None else None,
            "flags": getattr(parsed, "unknown_short", None),
            "is_link": getattr(parsed, "is_link", None),
            "oletools_fallback": True,
        }
    except Exception:
        return None


def _decode_native(data: bytes, *, ansi_encoding: str | None, package: bool) -> dict[str, Any]:
    failures = []
    # Stream-name conventions differ across producers; try the declared
    # variant first, then the alternate bounded representation.
    for variant in (package, not package):
        try:
            return parse_ole10native(data, ansi_encoding=ansi_encoding, package=variant)
        except Exception as exc:
            failures.append(exc)
    for variant in (package, not package):
        fallback = _native_with_oletools(data, package=variant, ansi_encoding=ansi_encoding)
        if fallback is not None:
            fallback["variant_attempted"] = variant
            return fallback
    raise failures[0]


def _property_sets(ole: Any, stream_paths: list[list[str]], errors: list[str]) -> dict[str, Any]:
    result: dict[str, Any] = {}
    for path in stream_paths:
        name = path[-1] if path else ""
        if not name.startswith("\x05"):
            continue
        try:
            props = ole.getproperties(path, convert_time=True)
            result["/".join(path)] = {str(key): value for key, value in props.items()}
        except Exception as exc:
            errors.append(f"property set {'/'.join(path)}: {exc}")
    return result


def _path_index(paths: list[list[str]]) -> dict[tuple[str, ...], tuple[str, ...]]:
    return {tuple(part.casefold() for part in path): tuple(path) for path in paths}



def _value_at(value: Any, dotted_path: str) -> Any:
    for part in dotted_path.split("."):
        value = value.get(part) if isinstance(value, dict) else getattr(value, part, None)
    return value


def _run_registry(registry: Any, streams: dict[tuple[str, ...], bytes], ansi_encoding: str | None, errors: list[str]):
    """Run opt-in schemas and custom decoders for application-specific streams."""
    if registry is None:
        return {}
    parsed_by_format: dict[str, dict[str, Any]] = {}
    streams_casefold = {
        tuple(part.casefold() for part in path): value
        for path, value in streams.items()
    }
    for spec in getattr(registry, "formats", ()):
        data = streams_casefold.get(tuple(part.casefold() for part in spec.stream_path))
        if data is None:
            continue
        try:
            parsed = spec.schema.parse(data)
            if any(_value_at(parsed, key) != expected for key, expected in spec.required_values.items()):
                continue

            def pick(fields):
                for field_spec in fields:
                    value = _value_at(parsed, field_spec.path)
                    if isinstance(value, bytes):
                        encoding = field_spec.encoding or ansi_encoding
                        if not encoding:
                            continue
                        try:
                            value = value.decode(encoding).rstrip("\x00")
                        except (LookupError, UnicodeDecodeError):
                            continue
                    if isinstance(value, str):
                        return value.rstrip("\x00")
                return None

            payload = _value_at(parsed, spec.payload_field) if spec.payload_field else None
            parsed_by_format[spec.format_id] = {
                "payload": payload if isinstance(payload, bytes) else None,
                "name": pick(spec.name_fields),
                "text": pick(spec.text_fields),
                "priority": spec.priority,
            }
        except Exception as exc:
            errors.append(f"registered format {spec.format_id}: {exc}")
    for decoder in getattr(registry, "decoders", ()):
        try:
            item = decoder.decode(streams, parsed_by_format)
            if item is not None:
                parsed_by_format[item.format_id] = {
                    "payload": item.payload,
                    "name": item.name,
                    "text": item.text,
                    "fields": item.fields,
                    "priority": getattr(decoder, "priority", 0),
                }
        except Exception as exc:
            errors.append(
                f"registered decoder {getattr(decoder, 'format_id', type(decoder).__name__)}: {exc}"
            )
    return parsed_by_format


def parse_ole(
    raw,
    *,
    registry=None,
    ansi_encoding: str | None = None,
    include_stream_blobs: bool = True,
    max_nesting_depth: int = 1,
    max_nested_bytes: int = 32 * 1024 * 1024,
    _depth: int = 0,
    _seen_hashes: set[bytes] | None = None,
) -> OleParseResult:
    if not isinstance(max_nesting_depth, int) or max_nesting_depth < 0:
        raise ValueError("max_nesting_depth must be a non-negative integer")
    if not isinstance(max_nested_bytes, int) or max_nested_bytes < 0:
        raise ValueError("max_nested_bytes must be a non-negative integer")
    """Parse a CFB file or classify an embedded file without losing its bytes.

    CFB directory/FAT/MiniFAT handling is delegated to the established olefile
    implementation.  Standard OLE streams are decoded here; unrecognized
    application streams are retained as raw records.
    """
    if isinstance(raw, str):
        from pathlib import Path
        raw = Path(raw).read_bytes()
    elif isinstance(raw, (bytes, bytearray, memoryview)):
        raw = bytes(raw)
    elif hasattr(raw, "read"):
        raw = raw.read()
    else:
        try:
            from pathlib import Path
            raw = Path(raw).read_bytes()
        except (TypeError, OSError) as exc:
            raise TypeError("raw must be bytes-like, a filesystem path, or a binary file object") from exc
    raw = bytes(raw)
    import hashlib
    raw_digest = hashlib.sha256(raw).digest()
    container_token = raw_digest.hex()[:16]
    if _seen_hashes is None:
        _seen_hashes = {raw_digest}
    signature = detect_signature(raw)
    if not raw.startswith(CFB_MAGIC):
        if signature and signature.format_id == "rtf":
            return _parse_rtf(raw, ansi_encoding=ansi_encoding)
        if signature:
            return OleParseResult(
                raw, "EMBEDDED_FILE", False, "not_ole",
                format_id=signature.format_id, payload_blob=raw,
                metadata={"signature_extension": signature.extension},
            )
        return OleParseResult(raw, "UNKNOWN", False, "opaque_file")

    try:
        container_info = _cfb_header(raw)
    except Exception as exc:
        return OleParseResult(raw, "OLE", True, "invalid_ole", errors=[str(exc)])

    try:
        import olefile
    except ImportError:
        return OleParseResult(
            raw, "OLE_COMPOUND_FILE", True, "opaque",
            format_id="cfb", container_info=container_info,
            errors=["Install olefile (pip install olecore-xlsx[ole]) to read CFB streams"],
        )

    errors: list[str] = []
    streams: list[StreamRecord] = []
    storages: list[StorageRecord] = []
    stream_data: dict[tuple[str, ...], bytes] = {}
    stream_paths: list[list[str]] = []
    storage_paths: list[list[str]] = []
    metadata: dict[str, Any] = {}

    try:
        with olefile.OleFileIO(io.BytesIO(raw)) as ole:
            stream_paths = ole.listdir(streams=True, storages=False)
            storage_paths = ole.listdir(streams=False, storages=True)
            root_entry = getattr(ole, "root", None)
            root_clsid = getattr(root_entry, "clsid", None) if root_entry is not None else None
            try:
                root_ctime = root_entry.getctime() if root_entry is not None else None
            except Exception:
                root_ctime = None
            try:
                root_mtime = root_entry.getmtime() if root_entry is not None else None
            except Exception:
                root_mtime = None
            storages.append(StorageRecord((), clsid=root_clsid, modified=_to_datetime(root_mtime)))
            metadata["root_storage"] = {
                "clsid": root_clsid,
                "created": _to_datetime(root_ctime),
                "modified": _to_datetime(root_mtime),
            }
            for path in stream_paths:
                key = tuple(path)
                try:
                    data = ole.openstream(path).read()
                    stream_data[key] = data
                    streams.append(StreamRecord(
                        key, len(data), data if include_stream_blobs else None,
                        clsid=_safe_call(ole, "getclsid", path),
                        modified=_to_datetime(_safe_call(ole, "getmtime", path)),
                    ))
                except Exception as exc:
                    errors.append(f"stream {'/'.join(path)}: {exc}")
                    streams.append(StreamRecord(key, 0, None, parse_error=str(exc)))

            for path in storage_paths:
                storages.append(StorageRecord(
                    tuple(path),
                    clsid=_safe_call(ole, "getclsid", path),
                    modified=_to_datetime(_safe_call(ole, "getmtime", path)),
                ))

            metadata["property_sets"] = _property_sets(ole, stream_paths, errors)
            detailed_property_sets = {}
            for property_path, property_blob in stream_data.items():
                if property_path and property_path[-1].startswith("\x05"):
                    try:
                        detailed_property_sets["/".join(property_path)] = parse_property_set_stream(
                            property_blob, ansi_encoding=ansi_encoding
                        )
                    except Exception as exc:
                        errors.append(f"property set {'/'.join(property_path)}: {exc}")
            metadata["property_sets_detailed"] = detailed_property_sets
            lower_names = {part.casefold() for path in stream_paths for part in path}
            document_families = []
            for required, family in (
                ("worddocument", "legacy_word"),
                ("workbook", "legacy_excel"),
                ("book", "legacy_excel"),
                ("powerpoint document", "legacy_powerpoint"),
                ("visiodocument", "legacy_visio"),
                ("__properties_version1.0", "outlook_msg"),
                ("_stringpool", "windows_installer"),
                ("_stringdata", "windows_installer"),
                ("_tables", "windows_installer"),
                ("database", "access_database"),
            ):
                if required in lower_names and family not in document_families:
                    document_families.append(family)
            metadata["document_families"] = document_families
            registered_formats = _run_registry(registry, stream_data, ansi_encoding, errors)
            metadata["registered_formats"] = {
                key: {name: value for name, value in item.items() if name != "payload"}
                for key, item in registered_formats.items()
            }
            metadata["parsing_issues"] = [
                {"type": getattr(kind, "__name__", str(kind)), "message": str(message)}
                for kind, message in getattr(ole, "parsing_issues", [])
            ]

            by_lower = _path_index(stream_paths)
            storage_keys = {tuple(p) for p in storage_paths}
            # A root-level object is valid too (for small OLE1 compatibility files).
            candidate_storage_paths: set[tuple[str, ...]] = {()}
            candidate_storage_paths.update(storage_keys)
            candidate_storage_paths.update(tuple(p[:-1]) for p in stream_paths if p)

            objects: list[OleEmbeddedObject] = []
            for storage in sorted(candidate_storage_paths, key=lambda p: (len(p), p)):
                def get_stream(name: str) -> tuple[tuple[str, ...], bytes] | None:
                    actual = by_lower.get(tuple(part.casefold() for part in storage + (name,)))
                    return (actual, stream_data[actual]) if actual in stream_data else None

                comp_item = get_stream(_COMP_OBJ)
                ole_item = get_stream(_OLE_STREAM)
                comp_fields = None
                ole_fields = None
                if comp_item:
                    try:
                        comp_fields = parse_comp_obj(comp_item[1], ansi_encoding=ansi_encoding)
                    except Exception as exc:
                        errors.append(f"CompObj {'/'.join(comp_item[0])}: {exc}")
                if ole_item:
                    try:
                        ole_fields = parse_ole_stream(ole_item[1])
                    except Exception as exc:
                        errors.append(f"OLEStream {'/'.join(ole_item[0])}: {exc}")

                presentations: list[dict[str, Any]] = []
                prefix = tuple(part.casefold() for part in storage)
                for actual_path, data in stream_data.items():
                    if tuple(part.casefold() for part in actual_path[:-1]) != prefix:
                        continue
                    base = actual_path[-1].casefold()
                    if base.startswith("\x02olepres") and len(base) == len("\x02olepres") + 3 and base[-3:].isdigit():
                        try:
                            presentation = parse_ole_presentation(data, ansi_encoding=ansi_encoding)
                            presentation["stream_path"] = actual_path
                            presentations.append(presentation)
                        except Exception as exc:
                            errors.append(f"OLEPresentation {'/'.join(actual_path)}: {exc}")
                            presentations.append({"stream_path": actual_path, "parse_error": str(exc), "raw": data})

                native_items = []
                for actual_path, data in stream_data.items():
                    if tuple(part.casefold() for part in actual_path[:-1]) != prefix:
                        continue
                    native_name = actual_path[-1].casefold()
                    if native_name not in _NATIVE_NAMES:
                        continue
                    package = native_name == "package"
                    try:
                        decoded = _decode_native(data, ansi_encoding=ansi_encoding, package=package)
                        native_items.append((actual_path, decoded))
                    except Exception as exc:
                        errors.append(f"native stream {'/'.join(actual_path)}: {exc}")
                        native_items.append((actual_path, {"parse_error": str(exc), "raw": data}))

                has_ole_metadata = bool(comp_item or ole_item or presentations)
                if not native_items and not has_ole_metadata:
                    continue

                for native_path, native in native_items:
                    payload = native.get("payload")
                    if not isinstance(payload, bytes):
                        payload = None
                    payload_sig = detect_signature(payload) if payload is not None else None
                    comp_name = (comp_fields or {}).get("unicode_user_type") or (comp_fields or {}).get("ansi_user_type")
                    name = native.get("filename")
                    text_value = comp_name
                    fields = {
                        "comp_obj": comp_fields,
                        "ole_stream": ole_fields,
                        "native_stream": {k: v for k, v in native.items() if k != "payload"},
                        "presentation_count": len(presentations),
                        "native_stream_path": native_path,
                    }
                    object_id = (
                        "ole:" + container_token + ":"
                        + ("/".join(storage) or "root") + ":" + native_path[-1]
                    )
                    object_kind = (
                        "linked" if (native.get("is_link") is True or (ole_fields or {}).get("is_link"))
                        else "embedded" if payload is not None else "structured"
                    )
                    source_moniker = (ole_fields or {}).get("absolute_source_moniker_stream")
                    embedded = OleEmbeddedObject(
                        storage_path=storage, raw_blob=stream_data.get(tuple(native_path)),
                        name=name, text=text_value, payload_blob=payload,
                        format_id=payload_sig.format_id if payload_sig else ("ole10native" if payload is not None else None),
                        status=(
                            "decoded" if payload is not None
                            else "linked_reference" if object_kind == "linked"
                            else "invalid_native_stream"
                        ),
                        native_stream_path=native_path,
                        fields=fields,
                        presentations=presentations,
                        object_id=object_id,
                        object_kind=object_kind,
                        clsid=(ole_fields or {}).get("class_id"),
                        source_moniker=source_moniker,
                        nesting_level=_depth,
                    )
                    if isinstance(payload, bytes) and payload.startswith(CFB_MAGIC):
                        nested_digest = hashlib.sha256(payload).digest()
                        if _depth >= max_nesting_depth:
                            embedded.fields["nested_parse_status"] = "max_nesting_depth_reached"
                        elif len(payload) > max_nested_bytes:
                            embedded.fields["nested_parse_status"] = "max_nested_bytes_exceeded"
                        elif nested_digest in _seen_hashes:
                            embedded.fields["nested_parse_status"] = "duplicate_or_cyclic_payload_skipped"
                        else:
                            # Share the seen set across sibling branches and ancestors
                            # so duplicate nested CFB payloads are parsed only once.
                            _seen_hashes.add(nested_digest)
                            nested_result = parse_ole(
                                payload, registry=registry, ansi_encoding=ansi_encoding,
                                include_stream_blobs=include_stream_blobs,
                                max_nesting_depth=max_nesting_depth,
                                max_nested_bytes=max_nested_bytes,
                                _depth=_depth + 1, _seen_hashes=_seen_hashes,
                            )
                            embedded.fields["nested_parse_status"] = nested_result.status
                            embedded.fields["nested_parse_errors"] = nested_result.errors
                            embedded.fields["nested_stream_count"] = len(nested_result.streams)
                            if nested_result.is_ole and nested_result.status != "invalid_ole":
                                embedded.nested_objects = nested_result.objects
                                for nested_object in embedded.nested_objects:
                                    nested_object.parent_object_id = object_id
                    objects.append(embedded)

                if not native_items and has_ole_metadata:
                    comp_name = (comp_fields or {}).get("unicode_user_type") or (comp_fields or {}).get("ansi_user_type")
                    objects.append(OleEmbeddedObject(
                        storage_path=storage,
                        raw_blob=(ole_item[1] if ole_item else (comp_item[1] if comp_item else None)),
                        name=None, text=comp_name,
                        format_id="ole_storage_object", status="structured_no_payload",
                        fields={"comp_obj": comp_fields, "ole_stream": ole_fields},
                        presentations=presentations,
                        object_id=(
                            "ole:" + container_token + ":"
                            + ("/".join(storage) or "root") + ":structured"
                        ),
                        object_kind="linked" if (ole_fields or {}).get("is_link") else "structured",
                        clsid=(ole_fields or {}).get("class_id"),
                        source_moniker=(ole_fields or {}).get("absolute_source_moniker_stream"),
                        nesting_level=_depth,
                    ))

            for format_id, item in registered_formats.items():
                payload = item.get("payload")
                if not isinstance(payload, bytes):
                    continue
                match = detect_signature(payload)
                objects.append(OleEmbeddedObject(
                    storage_path=(),
                    name=item.get("name"),
                    text=item.get("text"),
                    payload_blob=payload,
                    format_id=match.format_id if match else format_id,
                    status="decoded",
                    fields={"registered_format": format_id, **item.get("fields", {})},
                    object_id=f"ole:{container_token}:registered:{format_id}",
                    object_kind="embedded",
                    nesting_level=_depth,
                ))

            metadata["storage_count"] = len(storages)
            metadata["stream_count"] = len(streams)
            metadata["embedded_object_count"] = len(objects)
            payload_objects = [obj for obj in objects if obj.payload_blob is not None]
            if len(payload_objects) == 1:
                only = payload_objects[0]
                status = "decoded"
                payload_blob = only.payload_blob
                declared_name, text_value, format_id = only.name, only.text, only.format_id
            elif len(payload_objects) > 1:
                status, payload_blob, declared_name, text_value, format_id = (
                    "multiple_payloads", None, None, None, "cfb"
                )
            elif objects:
                status, payload_blob, declared_name, text_value, format_id = (
                    "structured", None, objects[0].name, objects[0].text, "cfb"
                )
            else:
                status, payload_blob, declared_name, text_value, format_id = (
                    "opaque", None, None, None, "cfb"
                )

            return OleParseResult(
                raw, "OLE_COMPOUND_FILE", True, status,
                declared_name=declared_name, text=text_value,
                format_id=format_id, payload_blob=payload_blob,
                streams=streams, errors=errors, storages=storages,
                objects=objects, metadata=metadata,
                container_info=container_info,
            )
    except Exception as exc:
        return OleParseResult(
            raw, "OLE_COMPOUND_FILE", True, "invalid_ole",
            format_id="cfb", streams=streams, storages=storages,
            errors=errors + [str(exc)], container_info=container_info,
        )
