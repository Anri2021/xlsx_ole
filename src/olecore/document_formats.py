"""One-call decoders for higher-level document formats stored in OLE/CFB.

The adapters delegate to maintained format libraries where practical:
extract-msg for Outlook MSG, xlrd for legacy BIFF/XLS, oletools for VBA,
and msitools' msiinfo command for Windows Installer databases.
No embedded content is executed.
"""
from __future__ import annotations

import io
import json
import os
import shutil
import subprocess
import tempfile
import zipfile
from datetime import date, datetime
from pathlib import Path

from .model import DocumentParseResult, DocumentRecord
from .parser import CFB_MAGIC, parse_ole
from .biff_drawing import parse_biff_drawing_stream


def _read_bytes(source):
    """Read bytes from a path, file-like object, or bytes-like value."""
    filename = None
    if isinstance(source, (bytes, bytearray, memoryview)):
        return bytes(source), None
    if hasattr(source, "read"):
        name = getattr(source, "name", None)
        filename = str(name) if name else None
        data = source.read()
        if not isinstance(data, (bytes, bytearray, memoryview)):
            raise TypeError("file-like source must be opened in binary mode")
        return bytes(data), filename
    path = Path(source)
    return path.read_bytes(), str(path)


def _safe_attr(obj, name: str, default=None):
    try:
        value = getattr(obj, name)
        return value() if callable(value) and name.startswith("get") else value
    except Exception:
        return default


def _as_text(value):
    if value is None:
        return None
    if isinstance(value, bytes):
        return value.decode("utf-8", errors="replace")
    if isinstance(value, (str, int, float, bool)):
        return value
    if isinstance(value, (datetime, date)):
        return value.isoformat()
    return str(value)


def _failure(data: bytes, format_id: str, parser: str | None, status: str, message: str):
    return DocumentParseResult(
        raw_blob=data, format_id=format_id, parser=parser, status=status,
        errors=[message],
    )


def parse_msg(source, *, include_body: bool = True, override_encoding: str | None = None) -> DocumentParseResult:
    """Decode an Outlook .msg file and its attachments through extract-msg."""
    data, filename = _read_bytes(source)
    try:
        import extract_msg
    except ImportError:
        return _failure(data, "msg", None, "unsupported_dependency",
                        "Install extract-msg: pip install olecore-xlsx[msg]")

    message = None
    errors = []
    records = []
    metadata = {}
    try:
        message = extract_msg.openMsg(data, strict=True, overrideEncoding=override_encoding)
        for key in (
            "subject", "sender", "to", "cc", "bcc", "date", "receivedTime",
            "messageId", "inReplyTo", "importanceString", "classType", "isRead", "isSent",
        ):
            value = _safe_attr(message, key)
            if value is not None:
                metadata[key] = _as_text(value)

        if include_body:
            body = _safe_attr(message, "body")
            if isinstance(body, str):
                records.append(DocumentRecord(
                    kind="body_text", text=body, payload_blob=body.encode("utf-8"),
                    format_id="text/plain", fields={"source_property": "body"},
                ))
            html_body = _safe_attr(message, "htmlBody")
            if isinstance(html_body, bytes):
                records.append(DocumentRecord(
                    kind="body_html", raw_blob=html_body, payload_blob=html_body,
                    format_id="text/html", fields={"source_property": "htmlBody"},
                ))
            rtf_body = _safe_attr(message, "rtfBody")
            if isinstance(rtf_body, bytes):
                records.append(DocumentRecord(
                    kind="body_rtf", raw_blob=rtf_body, payload_blob=rtf_body,
                    format_id="application/rtf", fields={"source_property": "rtfBody"},
                ))

        try:
            attachments = list(_safe_attr(message, "attachments", []) or [])
        except Exception as exc:
            attachments = []
            errors.append(f"attachments: {exc}")

        for index, attachment in enumerate(attachments, 1):
            long_name = _safe_attr(attachment, "longFilename")
            short_name = _safe_attr(attachment, "shortFilename")
            reported_name = _safe_attr(attachment, "name")
            name = next(
                (value for value in (long_name, short_name, reported_name)
                 if isinstance(value, str) and value.strip()),
                None,
            )
            value = _safe_attr(attachment, "data")
            payload = bytes(value) if isinstance(value, (bytes, bytearray, memoryview)) else None
            is_embedded_message = payload is None and value is not None and hasattr(value, "attachments")
            fields = {
                "index": index,
                "mimetype": _as_text(_safe_attr(attachment, "mimetype")),
                "content_id": _as_text(_safe_attr(attachment, "contentId")),
                "hidden": _safe_attr(attachment, "hidden"),
                "attachment_type": _as_text(_safe_attr(attachment, "type")),
                "embedded_message": bool(is_embedded_message),
            }
            if is_embedded_message:
                fields["embedded_message_subject"] = _as_text(_safe_attr(value, "subject"))
            records.append(DocumentRecord(
                kind="attachment", name=name, raw_blob=payload, payload_blob=payload,
                format_id=fields["mimetype"],
                status="decoded" if payload is not None or is_embedded_message else "metadata_only",
                fields=fields,
            ))

        metadata["attachment_count"] = len(attachments)
        metadata["filename"] = filename
        metadata["message_class"] = type(message).__name__
        return DocumentParseResult(
            data, "msg", "extract-msg", "decoded",
            metadata=metadata, records=records, errors=errors,
        )
    except Exception as exc:
        return DocumentParseResult(
            data, "msg", "extract-msg", "invalid_or_unsupported",
            metadata=metadata, records=records, errors=errors + [str(exc)],
        )
    finally:
        close = getattr(message, "close", None)
        if callable(close):
            try:
                close()
            except Exception:
                pass


def parse_biff_xls(
    source,
    *,
    include_cell_values: bool = True,
    max_rows_per_sheet: int | None = 100_000,
    max_cells_per_sheet: int | None = 2_000_000,
    encoding_override: str | None = None,
) -> DocumentParseResult:
    """Read legacy Excel BIFF (.xls) workbooks using xlrd.

    xlrd focuses on workbook/sheet/cell data. It does not decode VBA projects,
    charts or embedded OLE objects; those are separate records in the underlying
    CFB catalog or can be decoded with parse_vba().
    """
    data, filename = _read_bytes(source)
    try:
        import xlrd
    except ImportError:
        return _failure(data, "biff", None, "unsupported_dependency",
                        "Install xlrd: pip install olecore-xlsx[biff]")

    workbook = None
    records = []
    errors = []
    metadata = {"filename": filename}
    try:
        workbook = xlrd.open_workbook(
            file_contents=data, on_demand=False, ragged_rows=True,
            formatting_info=False, encoding_override=encoding_override,
        )
        metadata.update({
            "biff_version": getattr(workbook, "biff_version", None),
            "encoding": getattr(workbook, "encoding", None),
            "datemode": getattr(workbook, "datemode", None),
            "sheet_names": list(workbook.sheet_names()),
            "sheet_count": workbook.nsheets,
            "name_count": len(getattr(workbook, "name_obj_list", []) or []),
            "xlrd_version": getattr(xlrd, "__version__", None),
        })

        for sheet_index in range(workbook.nsheets):
            sheet = workbook.sheet_by_index(sheet_index)
            nrows, ncols = sheet.nrows, sheet.ncols
            selected_rows = nrows if max_rows_per_sheet is None else min(nrows, max_rows_per_sheet)
            if max_cells_per_sheet is not None and ncols:
                selected_rows = min(selected_rows, max_cells_per_sheet // ncols)
            selected_rows = max(0, selected_rows)
            truncated = selected_rows < nrows
            fields = {
                "index": sheet_index,
                "nrows": nrows,
                "ncols": ncols,
                "visibility": getattr(sheet, "visibility", None),
                "rows_returned": selected_rows if include_cell_values else 0,
                "truncated": truncated if include_cell_values else False,
            }
            if include_cell_values:
                values = []
                cell_types = []
                for row_index in range(selected_rows):
                    value_row = []
                    type_row = []
                    for col_index in range(ncols):
                        cell = sheet.cell(row_index, col_index)
                        value = cell.value
                        cell_type = cell.ctype
                        if cell_type in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK):
                            value = None
                        elif cell_type == xlrd.XL_CELL_BOOLEAN:
                            value = bool(value)
                        elif cell_type == xlrd.XL_CELL_ERROR:
                            value = xlrd.biffh.error_text_from_code.get(int(value), f"#ERROR({value})")
                        elif cell_type == xlrd.XL_CELL_DATE:
                            try:
                                value = xlrd.xldate_as_datetime(value, workbook.datemode)
                            except Exception as exc:
                                errors.append(f"sheet {sheet.name} cell ({row_index + 1},{col_index + 1}): {exc}")
                        value_row.append(value)
                        type_row.append(cell_type)
                    values.append(value_row)
                    cell_types.append(type_row)
                fields["rows"] = values
                fields["cell_types"] = cell_types
            records.append(DocumentRecord(
                kind="worksheet", name=sheet.name, format_id="biff-worksheet", fields=fields,
            ))

        if data.startswith(CFB_MAGIC):
            try:
                import olefile
                with olefile.OleFileIO(io.BytesIO(data)) as compound:
                    metadata["ole_storage_paths"] = [
                        "/".join(path) for path in compound.listdir(streams=False, storages=True)
                    ]
                    metadata["ole_stream_paths"] = [
                        "/".join(path) for path in compound.listdir(streams=True, storages=False)
                    ]
                    for stream_name in ("Workbook", "Book"):
                        if compound.exists([stream_name]):
                            stream_blob = compound.openstream([stream_name]).read()
                            records.append(DocumentRecord(
                                kind="biff_workbook_stream", name=stream_name,
                                raw_blob=stream_blob, format_id="biff-stream",
                                fields={"size": len(stream_blob)},
                            ))
                            try:
                                drawing = parse_biff_drawing_stream(stream_blob)
                                records.append(DocumentRecord(
                                    kind="biff_drawing_inventory",
                                    raw_blob=drawing.get("drawing_raw"),
                                    format_id="biff-drawing",
                                    fields={key: value for key, value in drawing.items()
                                            if key != "drawing_raw"},
                                ))
                                metadata["biff_drawing_record_count"] = drawing["record_count"]
                                metadata["biff_obj_record_count"] = drawing["obj_record_count"]
                            except Exception as drawing_exc:
                                errors.append(f"BIFF drawing inventory: {drawing_exc}")
                                records.append(DocumentRecord(
                                    kind="biff_drawing_inventory", status="invalid_or_unsupported",
                                    format_id="biff-drawing",
                                    fields={"parse_error": str(drawing_exc)},
                                ))
                            break
            except ImportError:
                errors.append("Install olefile to retain the original Workbook/Book stream separately.")
            except Exception as exc:
                errors.append(f"raw BIFF stream preservation: {exc}")

            try:
                compound_result = parse_ole(data)
                flattened = []
                def collect_embedded(items, parent_id=None):
                    for item in items:
                        flattened.append((item, parent_id))
                        collect_embedded(item.nested_objects, item.object_id)
                collect_embedded(compound_result.objects)
                for item, parent_id in flattened:
                    records.append(DocumentRecord(
                        kind="embedded_ole_object",
                        name=item.name,
                        text=item.text,
                        raw_blob=item.raw_blob,
                        payload_blob=item.payload_blob,
                        format_id=item.format_id,
                        status=item.status,
                        fields={
                            "object_id": item.object_id,
                            "parent_object_id": item.parent_object_id or parent_id,
                            "storage_path": list(item.storage_path),
                            "native_stream_path": list(item.native_stream_path or ()),
                            "object_kind": item.object_kind,
                            "clsid": item.clsid,
                            "prog_id": item.prog_id,
                            "nesting_level": item.nesting_level,
                            "presentations": item.presentations,
                        },
                    ))
                metadata["embedded_ole_object_count"] = len(flattened)
                metadata["ole_parse_errors"] = compound_result.errors
            except Exception as exc:
                errors.append(f"embedded OLE inventory: {exc}")

        return DocumentParseResult(
            data, "biff", "xlrd", "decoded", metadata=metadata,
            records=records, errors=errors,
        )
    except Exception as exc:
        return DocumentParseResult(
            data, "biff", "xlrd", "invalid_or_unsupported",
            metadata=metadata, records=records, errors=errors + [str(exc)],
        )
    finally:
        if workbook is not None:
            release = getattr(workbook, "release_resources", None)
            if callable(release):
                try:
                    release()
                except Exception:
                    pass


def parse_vba(
    source,
    *,
    filename: str | None = None,
    analyze: bool = True,
    include_decoded_strings: bool = False,
) -> DocumentParseResult:
    """Extract VBA source and static findings with oletools; never execute macros."""
    data, input_name = _read_bytes(source)
    label = filename or input_name or "embedded-office-file.bin"
    try:
        from oletools.olevba import VBA_Parser
    except ImportError:
        return _failure(data, "vba", None, "unsupported_dependency",
                        "Install oletools: pip install olecore-xlsx[ole]")

    parser = None
    records = []
    errors = []
    metadata = {"filename": label}
    try:
        parser = VBA_Parser(label, data=data)
        has_vba = bool(parser.detect_vba_macros())
        has_xlm = False
        detect_xlm = getattr(parser, "detect_xlm_macros", None)
        if callable(detect_xlm):
            try:
                has_xlm = bool(detect_xlm())
            except Exception as exc:
                errors.append(f"XLM detection: {exc}")

        metadata.update({
            "oletools_type": _as_text(getattr(parser, "type", None)),
            "contains_vba": has_vba,
            "contains_xlm": has_xlm,
        })
        if has_vba:
            try:
                for index, item in enumerate(parser.extract_macros(), 1):
                    source_filename, stream_path, module_name, code_text = item
                    if isinstance(stream_path, (list, tuple)):
                        stream_path_text = "/".join(str(part) for part in stream_path)
                    else:
                        stream_path_text = _as_text(stream_path)
                    text = code_text if isinstance(code_text, str) else _as_text(code_text) or ""
                    records.append(DocumentRecord(
                        kind="vba_module", name=_as_text(module_name), text=text,
                        payload_blob=text.encode("utf-8"), format_id="vba-source",
                        fields={
                            "index": index,
                            "container_filename": _as_text(source_filename),
                            "stream_path": stream_path_text,
                            "module_name": _as_text(module_name),
                            "source_encoding": "utf-8",
                        },
                    ))
            except Exception as exc:
                errors.append(f"VBA source extraction: {exc}")

        if analyze:
            analyze_fn = getattr(parser, "analyze_macros", None)
            if callable(analyze_fn):
                try:
                    findings = analyze_fn(show_decoded_strings=include_decoded_strings) or []
                    for finding in findings:
                        if len(finding) >= 3:
                            kind, keyword, description = finding[:3]
                        else:
                            kind, keyword, description = "unknown", "", str(finding)
                        records.append(DocumentRecord(
                            kind="vba_finding", name=_as_text(keyword),
                            text=_as_text(description), format_id="vba-analysis",
                            fields={"category": _as_text(kind)},
                        ))
                except Exception as exc:
                    errors.append(f"VBA analysis: {exc}")

        metadata["module_count"] = sum(1 for item in records if item.kind == "vba_module")
        metadata["finding_count"] = sum(1 for item in records if item.kind == "vba_finding")
        status = "decoded" if has_vba else ("xlm_only" if has_xlm else "no_macros")
        return DocumentParseResult(
            data, "vba", "oletools", status,
            metadata=metadata, records=records, errors=errors,
        )
    except Exception as exc:
        return DocumentParseResult(
            data, "vba", "oletools", "invalid_or_unsupported",
            metadata=metadata, records=records, errors=errors + [str(exc)],
        )
    finally:
        close = getattr(parser, "close", None)
        if callable(close):
            try:
                close()
            except Exception:
                pass


def _decode_command_output(data: bytes) -> str:
    return data.decode("utf-8", errors="replace").replace("\r\n", "\n")


def _run_msiinfo(executable: str, args: list[str], *, timeout: int) -> bytes:
    completed = subprocess.run(
        [executable, *args], stdout=subprocess.PIPE, stderr=subprocess.PIPE,
        check=False, timeout=timeout,
    )
    if completed.returncode != 0:
        stderr = _decode_command_output(completed.stderr).strip()
        raise RuntimeError(stderr or f"msiinfo {args[0]} failed with exit code {completed.returncode}")
    return completed.stdout


def parse_msi(
    source,
    *,
    include_table_exports: bool = True,
    include_stream_data: bool = False,
    analyze_custom_actions: bool = True,
    max_tables: int = 256,
    max_table_bytes: int = 8 * 1024 * 1024,
    timeout: int = 30,
) -> DocumentParseResult:
    """Inspect MSI tables and streams using msitools' msiinfo backend.

    msiinfo reads the installer database and exports rows/streams without running
    installer actions. If pymsi is available, its static analysis command is
    also used for richer CustomAction/package findings.
    """
    data, filename = _read_bytes(source)
    executable = shutil.which("msiinfo")
    pymsi_executable = shutil.which("pymsi")
    if executable is None and pymsi_executable is None:
        return _failure(
            data, "msi", None, "unsupported_dependency",
            "Install msitools (msiinfo) to decode MSI tables and streams; pymsi CLI is an optional static-analysis backend.",
        )

    records = []
    errors = []
    metadata = {"filename": filename}
    with tempfile.NamedTemporaryFile(suffix=".msi", delete=False) as temporary:
        temporary.write(data)
        msi_path = temporary.name

    try:
        if executable is not None:
            try:
                table_output = _run_msiinfo(executable, ["tables", msi_path], timeout=timeout)
                stream_output = _run_msiinfo(executable, ["streams", msi_path], timeout=timeout)
                summary_output = _run_msiinfo(executable, ["suminfo", msi_path], timeout=timeout)
                tables = [line.strip() for line in _decode_command_output(table_output).splitlines() if line.strip()]
                streams = [line.strip() for line in _decode_command_output(stream_output).splitlines() if line.strip()]
                metadata.update({
                    "table_names": tables,
                    "table_count": len(tables),
                    "stream_names": streams,
                    "stream_count": len(streams),
                    "summary_information": _decode_command_output(summary_output),
                    "msitools_backend": executable,
                })
                records.append(DocumentRecord(
                    kind="msi_summary", text=metadata["summary_information"],
                    raw_blob=summary_output, format_id="msi-summary",
                ))

                if include_table_exports:
                    for table_name in tables[:max_tables]:
                        try:
                            output = _run_msiinfo(
                                executable, ["export", msi_path, table_name], timeout=timeout
                            )
                            original_size = len(output)
                            truncated = original_size > max_table_bytes
                            stored = output[:max_table_bytes] if truncated else output
                            records.append(DocumentRecord(
                                kind="msi_table", name=table_name,
                                text=_decode_command_output(stored), raw_blob=stored,
                                format_id="msi-table-export",
                                fields={
                                    "size": original_size,
                                    "truncated": truncated,
                                    "encoding": "utf-8-replacement",
                                },
                            ))
                        except Exception as exc:
                            errors.append(f"table {table_name}: {exc}")
                    if len(tables) > max_tables:
                        metadata["table_exports_truncated"] = len(tables) - max_tables

                if include_stream_data:
                    for stream_name in streams:
                        try:
                            blob = _run_msiinfo(
                                executable, ["extract", msi_path, stream_name], timeout=timeout
                            )
                            records.append(DocumentRecord(
                                kind="msi_stream", name=stream_name,
                                raw_blob=blob, payload_blob=blob, format_id="msi-stream",
                                fields={"size": len(blob)},
                            ))
                        except Exception as exc:
                            errors.append(f"stream {stream_name}: {exc}")
            except Exception as exc:
                errors.append(f"msiinfo: {exc}")

        if analyze_custom_actions and pymsi_executable is not None:
            try:
                analysis = subprocess.run(
                    [pymsi_executable, "analyze", msi_path, "--json"],
                    stdout=subprocess.PIPE, stderr=subprocess.PIPE,
                    check=False, timeout=timeout,
                )
                if analysis.returncode == 0:
                    try:
                        metadata["pymsi_analysis"] = json.loads(analysis.stdout.decode("utf-8"))
                    except (UnicodeDecodeError, json.JSONDecodeError):
                        records.append(DocumentRecord(
                            kind="msi_static_analysis", raw_blob=analysis.stdout,
                            text=_decode_command_output(analysis.stdout),
                            format_id="pymsi-analysis", fields={"json_parse_failed": True},
                        ))
                else:
                    errors.append("pymsi analyze: " + _decode_command_output(analysis.stderr).strip())
            except Exception as exc:
                errors.append(f"pymsi analyze: {exc}")

        status = "decoded" if executable is not None and metadata.get("table_count") is not None else (
            "partial" if metadata.get("pymsi_analysis") is not None else "invalid_or_unsupported"
        )
        metadata["record_count"] = len(records)
        return DocumentParseResult(
            data, "msi", "msiinfo" if executable else "pymsi",
            status, metadata=metadata, records=records, errors=errors,
        )
    finally:
        try:
            os.unlink(msi_path)
        except FileNotFoundError:
            pass


def _detect_document_format(data: bytes) -> tuple[str | None, dict[str, Any]]:
    """Conservative format detection; only explicit structural markers are used."""
    if data.startswith(CFB_MAGIC):
        try:
            parsed = parse_ole(data, include_stream_blobs=False)
            paths = [tuple(part.casefold() for part in item.path) for item in parsed.streams]
            root_names = {path[-1] for path in paths if len(path) == 1}
            all_names = {part for path in paths for part in path}
            details = {
                "cfb_stream_count": len(paths),
                "document_families": parsed.metadata.get("document_families", []),
            }

            if any(path[-1] == "__properties_version1.0" for path in paths):
                return "msg", details
            if {"_stringpool", "_stringdata", "_tables", "_columns"}.issubset(root_names):
                return "msi", details
            if "workbook" in root_names or "book" in root_names:
                details["contains_vba_project"] = any(
                    "vba" in part or part == "_vba_project_cur" for part in all_names
                )
                return "biff", details
            if any("vba" in part for path in paths for part in path) and (
                "dir" in all_names or "_vba_project" in all_names
            ):
                return "vba", details
            return None, details
        except Exception as exc:
            return None, {"cfb_detection_error": str(exc)}

    try:
        with zipfile.ZipFile(io.BytesIO(data)) as package:
            names = {name.casefold() for name in package.namelist()}
            vba_parts = sorted(name for name in names if name.endswith("/vbaproject.bin"))
            if vba_parts:
                return "vba", {"container": "openxml", "vba_parts": vba_parts}
    except (zipfile.BadZipFile, OSError):
        pass
    return None, {}


def parse_document(
    source,
    *,
    format_id: str | None = None,
    include_vba: bool = True,
    **options,
) -> DocumentParseResult:
    """Automatically identify and decode MSG, MSI, BIFF/XLS or VBA content.

    A legacy XLS containing a VBA project is decoded twice through the
    specialized xlrd and oletools readers, then combined in one result.
    File extensions are only a fallback hint when structural detection is
    inconclusive; the selected parser still validates the actual bytes.
    """
    data, filename = _read_bytes(source)
    selected = (format_id or "").strip().casefold().lstrip(".")
    aliases = {
        "xls": "biff", "excel-biff": "biff", "outlook-msg": "msg",
        "windows-installer": "msi", "macro": "vba",
    }
    selected = aliases.get(selected, selected)
    detected, detection = _detect_document_format(data)
    if not selected:
        selected = detected
        if selected is None and filename:
            suffix = Path(filename).suffix.casefold()
            selected = {
                ".msg": "msg",
                ".msi": "msi",
                ".xls": "biff",
                ".xlt": "biff",
                ".doc": "vba",
                ".dot": "vba",
                ".docm": "vba",
                ".dotm": "vba",
                ".xlsm": "vba",
                ".xlsb": "vba",
                ".ppt": "vba",
                ".pptm": "vba",
                ".ppsm": "vba",
                ".pub": "vba",
            }.get(suffix)

    if selected == "msg":
        result = parse_msg(data, **options)
    elif selected == "msi":
        result = parse_msi(data, **options)
    elif selected == "biff":
        result = parse_biff_xls(data, **options)
        if include_vba and detection.get("contains_vba"):
            vba_result = parse_vba(data, filename=filename)
            result.records.extend(vba_result.records)
            result.errors.extend(vba_result.errors)
            result.metadata["vba"] = vba_result.metadata
            result.metadata["vba_status"] = vba_result.status
    elif selected == "vba":
        result = parse_vba(data, filename=filename, **options)
    else:
        return DocumentParseResult(
            data, "unknown", None, "opaque",
            metadata={"filename": filename, "detection": detection},
        )

    result.metadata.setdefault("filename", filename)
    result.metadata["detection"] = detection
    return result
