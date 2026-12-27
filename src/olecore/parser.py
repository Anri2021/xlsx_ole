"""Lossless CFB/OLE reader built on olefile and the public MS-OLEDS layouts."""
from __future__ import annotations

import io
from typing import Any

from .cfb import CFB_MAGIC, catalog_cfb, inspect_cfb_header
from .model import OleEmbeddedObject, OleParseResult
from .ole_structures import (
    OleStructureError,
    parse_comp_obj,
    parse_ole10native,
    parse_ole_presentation,
    parse_ole_stream,
)
from .signatures import detect_signature
from .property_sets import parse_property_set_stream
_NATIVE_NAMES = {"\x01ole10native", "package"}
_COMP_OBJ = "\x01compobj"
_OLE_STREAM = "\x01ole"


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



def _validate_optional_limit(name: str, value: int | None) -> None:
    if value is not None and (not isinstance(value, int) or value < 0):
        raise ValueError(f"{name} must be a non-negative integer or None")


def parse_ole(\n    raw,\n    *,\n    ansi_encoding: str | None = None,
    include_stream_blobs: bool = True,
    max_nesting_depth: int = 1,
    max_nested_bytes: int = 32 * 1024 * 1024,
    max_stream_bytes: int | None = None,
    max_total_stream_bytes: int | None = None,
    max_directory_entries: int | None = 100_000,
    _depth: int = 0,
    _seen_hashes: set[bytes] | None = None,
) -> OleParseResult:
    """Catalog CFB Storage/Stream records and parse only public OLE structures.

    Application-private and vendor streams are never guessed or decoded. Their
    original bytes and paths remain available in the generic stream catalog.
    """
    if not isinstance(max_nesting_depth, int) or max_nesting_depth < 0:
        raise ValueError("max_nesting_depth must be a non-negative integer")
    if not isinstance(max_nested_bytes, int) or max_nested_bytes < 0:
        raise ValueError("max_nested_bytes must be a non-negative integer")
    _validate_optional_limit("max_stream_bytes", max_stream_bytes)
    _validate_optional_limit("max_total_stream_bytes", max_total_stream_bytes)
    _validate_optional_limit("max_directory_entries", max_directory_entries)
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
        if signature:
            return OleParseResult(
                raw, "EMBEDDED_FILE", False, "not_ole",
                format_id=signature.format_id, payload_blob=raw,
                metadata={"signature_extension": signature.extension},
            )
        return OleParseResult(raw, "UNKNOWN", False, "opaque_file")

    try:
        container_info = inspect_cfb_header(raw)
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
    streams = []
    storages = []
    stream_data: dict[tuple[str, ...], bytes] = {}
    stream_paths: list[list[str]] = []
    storage_paths: list[list[str]] = []
    metadata: dict[str, Any] = {}
    directory_entries = []
    objects: list[OleEmbeddedObject] = []

    try:
        with olefile.OleFileIO(io.BytesIO(raw)) as ole:
            catalog = catalog_cfb(
                ole,
                raw,
                container_info=container_info,
                include_stream_blobs=include_stream_blobs,
                max_stream_bytes=max_stream_bytes,
                max_total_stream_bytes=max_total_stream_bytes,
                max_directory_entries=max_directory_entries,
            )
            errors = list(catalog.errors)
            streams = catalog.streams
            storages = catalog.storages
            stream_data = catalog.stream_data
            stream_paths = catalog.stream_paths
            storage_paths = catalog.storage_paths
            directory_entries = catalog.directory_entries
            metadata = dict(catalog.metadata)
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

            objects = []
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
                                payload, ansi_encoding=ansi_encoding,
                                include_stream_blobs=include_stream_blobs,
                                max_nesting_depth=max_nesting_depth,
                                max_nested_bytes=max_nested_bytes,
                                max_stream_bytes=max_stream_bytes,
                                max_total_stream_bytes=max_total_stream_bytes,
                                max_directory_entries=max_directory_entries,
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

            classified_paths = {
                tuple(part.casefold() for part in path)
                for path in stream_data
                if path and (
                    path[-1].casefold() in {_COMP_OBJ.casefold(), _OLE_STREAM.casefold()}
                    or path[-1].casefold() in _NATIVE_NAMES
                    or path[-1].startswith("\x05")
                    or (
                        path[-1].casefold().startswith("\x02olepres")
                        and path[-1][-3:].isdigit()
                    )
                )
            }
            metadata["unclassified_stream_paths"] = [
                list(path) for path in stream_paths
                if tuple(part.casefold() for part in path) not in classified_paths
            ]
            metadata["unclassified_stream_count"] = len(metadata["unclassified_stream_paths"])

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
                directory_entries=directory_entries,
            )
    except Exception as exc:
        return OleParseResult(
            raw, "OLE_COMPOUND_FILE", True, "invalid_ole",
            format_id="cfb", streams=streams, storages=storages,
            errors=errors + [str(exc)], container_info=container_info,
            metadata=metadata, objects=objects,
            directory_entries=directory_entries,
        )
