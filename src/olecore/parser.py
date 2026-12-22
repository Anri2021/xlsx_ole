"""Lossless CFB/OLE reader built on olefile and the public MS-OLEDS layouts."""
from __future__ import annotations

import io
from typing import Any

from .cfb import CFB_MAGIC, catalog_cfb, inspect_cfb_header
from .model import ExtractedContent, OleEmbeddedObject, OleParseResult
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



def _value_at(value: Any, dotted_path: str) -> Any:
    for part in dotted_path.split("."):
        value = value.get(part) if isinstance(value, dict) else getattr(value, part, None)
    return value


def _run_registry(
    registry: Any,
    streams: dict[tuple[str, ...], bytes],
    storage_clsids: dict[tuple[str, ...], str | None],
    ansi_encoding: str | None,
    errors: list[str],
) -> dict[str, ExtractedContent]:
    """Run optional decoders after the generic CFB catalog has been built.

    A parser may return metadata without a payload. Every successful result is
    retained so parser output never becomes the only copy of source content.
    """
    if registry is None:
        return {}
    parsed_by_format: dict[str, dict[str, Any]] = {}
    decoded: dict[str, ExtractedContent] = {}
    streams_by_key: dict[tuple[str, ...], list[tuple[str, ...]]] = {}
    for path in streams:
        streams_by_key.setdefault(tuple(part.casefold() for part in path), []).append(path)

    def pick(parsed: Any, fields: tuple[Any, ...]) -> str | None:
        for field_spec in fields:
            value = _value_at(parsed, field_spec.path)
            if isinstance(value, (bytes, bytearray, memoryview)):
                encoding = field_spec.encoding or ansi_encoding
                if not encoding:
                    continue
                try:
                    value = bytes(value).decode(encoding).rstrip("\x00")
                except (LookupError, UnicodeDecodeError):
                    continue
            if isinstance(value, str):
                return value.rstrip("\x00")
        return None

    for spec in getattr(registry, "formats", ()):
        path_key = tuple(part.casefold() for part in spec.stream_path)
        matches = streams_by_key.get(path_key, [])
        if not matches:
            continue
        if len(matches) > 1:
            errors.append(
                f"registered format {spec.format_id}: ambiguous case-insensitive stream path"
            )
            continue
        actual_path = matches[0]
        data = streams[actual_path]
        if spec.max_input_bytes is not None and len(data) > spec.max_input_bytes:
            errors.append(
                f"registered format {spec.format_id}: input stream exceeds "
                f"max_input_bytes ({len(data)} > {spec.max_input_bytes})"
            )
            continue
        if spec.storage_clsid is not None:
            actual_clsid = storage_clsids.get(actual_path[:-1])
            if not actual_clsid or str(actual_clsid).strip("{}").upper() != spec.storage_clsid:
                continue
        try:
            parsed = spec.schema.parse(data)
            if any(_value_at(parsed, key) != expected for key, expected in spec.required_values.items()):
                continue
            payload_value = _value_at(parsed, spec.payload_field) if spec.payload_field else None
            payload = (
                bytes(payload_value)
                if isinstance(payload_value, (bytes, bytearray, memoryview)) else None
            )
            result = ExtractedContent(
                format_id=spec.format_id,
                payload=payload,
                name=pick(parsed, spec.name_fields),
                text=pick(parsed, spec.text_fields),
                fields={"matched_stream_path": list(actual_path), "schema": type(spec.schema).__name__},
                source_streams=(actual_path,),
                decoder_id=f"schema:{spec.format_id}",
                status="decoded",
                priority=spec.priority,
            )
            decoded[spec.format_id] = result
            parsed_by_format[spec.format_id] = {
                "payload": result.payload,
                "name": result.name,
                "text": result.text,
                "fields": result.fields,
                "source_streams": result.source_streams,
                "status": result.status,
                "priority": result.priority,
            }
        except Exception as exc:
            errors.append(f"registered format {spec.format_id}: {exc}")

    for decoder in getattr(registry, "decoders", ()):
        format_id = getattr(decoder, "format_id", type(decoder).__name__)
        try:
            item = decoder.decode(streams, parsed_by_format)
            if item is None:
                continue
            if not isinstance(item, ExtractedContent):
                raise TypeError("decode() must return ExtractedContent or None")
            if item.format_id != format_id:
                raise ValueError(
                    f"decoder format_id {format_id!r} returned {item.format_id!r}"
                )
            source_paths = tuple(tuple(path) for path in item.source_streams)
            if not source_paths:
                source_paths = tuple(streams.keys())
            missing = [path for path in source_paths if path not in streams]
            if missing:
                raise ValueError(f"decoder referenced unknown source streams: {missing!r}")
            payload = (
                bytes(item.payload)
                if isinstance(item.payload, (bytes, bytearray, memoryview)) else None
            )
            result = ExtractedContent(
                format_id=item.format_id,
                payload=payload,
                name=item.name if isinstance(item.name, str) else None,
                text=item.text if isinstance(item.text, str) else None,
                fields=dict(item.fields) if isinstance(item.fields, dict) else {},
                source_streams=source_paths,
                decoder_id=item.decoder_id or type(decoder).__name__,
                status=item.status or "decoded",
                priority=getattr(decoder, "priority", item.priority),
            )
            decoded[result.format_id] = result
            parsed_by_format[result.format_id] = {
                "payload": result.payload,
                "name": result.name,
                "text": result.text,
                "fields": result.fields,
                "source_streams": result.source_streams,
                "status": result.status,
                "priority": result.priority,
            }
        except Exception as exc:
            errors.append(f"registered decoder {format_id}: {exc}")
    return decoded


def _detect_embedded_signature(data: bytes, registry=None):
    """Keep built-in signatures enabled while allowing caller-specific additions."""
    match = detect_signature(data)
    if match is not None or registry is None:
        return match
    return detect_signature(data, registry=registry)


def _validate_optional_limit(name: str, value: int | None) -> None:
    if value is not None and (not isinstance(value, int) or value < 0):
        raise ValueError(f"{name} must be a non-negative integer or None")


def parse_ole(
    raw,
    *,
    registry=None,
    signature_registry=None,
    ansi_encoding: str | None = None,
    include_stream_blobs: bool = True,
    max_nesting_depth: int = 1,
    max_nested_bytes: int = 32 * 1024 * 1024,
    max_stream_bytes: int | None = None,
    max_total_stream_bytes: int | None = None,
    max_directory_entries: int | None = 100_000,
    _depth: int = 0,
    _seen_hashes: set[bytes] | None = None,
) -> OleParseResult:
    """Catalog a CFB/OLE container and enrich it with optional format parsers.

    The generic layer always enumerates every Storage and Stream directory
    entry. Stream bytes are retained by default; optional per-stream and
    aggregate limits can mark oversized streams as unread without removing
    their path/size from the catalog. Known OLE structures are decoded by core
    standards readers. Vendor/application parsers run only when a registry is
    supplied, and their outputs are additive.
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
    signature = _detect_embedded_signature(raw, signature_registry)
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
    storage_clsids: dict[tuple[str, ...], str | None] = {}
    metadata: dict[str, Any] = {}
    decoded_formats: list[ExtractedContent] = []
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
            storage_clsids = catalog.storage_clsids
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
            registered_formats = _run_registry(
                registry, stream_data, storage_clsids, ansi_encoding, errors
            )
            decoded_formats = list(registered_formats.values())
            metadata["registered_formats"] = {
                key: {
                    "name": item.name,
                    "text": item.text,
                    "decoder_id": item.decoder_id,
                    "status": item.status,
                    "priority": item.priority,
                    "source_streams": [list(path) for path in item.source_streams],
                    "has_payload": item.payload is not None,
                    "fields": item.fields,
                }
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
                                payload, registry=registry, ansi_encoding=ansi_encoding,
                                include_stream_blobs=include_stream_blobs,
                                max_nesting_depth=max_nesting_depth,
                                max_nested_bytes=max_nested_bytes,
                                max_stream_bytes=max_stream_bytes,
                                max_total_stream_bytes=max_total_stream_bytes,
                                max_directory_entries=max_directory_entries,
                                signature_registry=signature_registry,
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
            for item in decoded_formats:
                source_paths = item.source_streams
                classified_paths.update(
                    tuple(part.casefold() for part in path) for path in source_paths
                )
                payload = item.payload
                match = _detect_embedded_signature(payload, signature_registry) if payload is not None else None
                primary_source = source_paths[0] if source_paths else ()
                storage_path = primary_source[:-1] if primary_source else ()
                raw_source = (
                    stream_data.get(primary_source)
                    if len(source_paths) == 1 else None
                )
                fields = {
                    **item.fields,
                    "registered_format": item.format_id,
                    "decoder_id": item.decoder_id,
                    "source_streams": [list(path) for path in source_paths],
                    "parser_priority": item.priority,
                }
                if match is not None:
                    fields["payload_signature_format_id"] = match.format_id
                objects.append(OleEmbeddedObject(
                    storage_path=storage_path,
                    raw_blob=raw_source,
                    name=item.name,
                    text=item.text,
                    payload_blob=payload,
                    format_id=item.format_id,
                    status=item.status,
                    fields=fields,
                    object_id=f"ole:{container_token}:registered:{item.format_id}",
                    object_kind="embedded" if payload is not None else "structured",
                    nesting_level=_depth,
                ))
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
                container_info=container_info, decoded_formats=decoded_formats,
                directory_entries=directory_entries,
            )
    except Exception as exc:
        return OleParseResult(
            raw, "OLE_COMPOUND_FILE", True, "invalid_ole",
            format_id="cfb", streams=streams, storages=storages,
            errors=errors + [str(exc)], container_info=container_info,
            metadata=metadata, objects=objects, decoded_formats=decoded_formats,
            directory_entries=directory_entries,
        )
