"""OLE 1.0 object adapter backed by python-oletools."""
from __future__ import annotations

from .model import OleEmbeddedObject, OleParseResult
from .signatures import detect_signature


def parse_ole1_object(raw, *, ansi_encoding: str | None = None) -> OleParseResult:
    """Parse a standalone OLE 1.0 ObjectHeader/EmbeddedObject or LinkedObject.

    python-oletools implements the legacy OLE 1.0 structure and Package stream
    variants. The wrapper retains the exact input bytes and never executes the
    embedded application payload.
    """
    data = bytes(raw)
    try:
        from oletools import oleobj
    except ImportError as exc:
        raise RuntimeError("Install oletools to parse OLE 1.0 objects: pip install olecore-xlsx[ole]") from exc

    parser = oleobj.OleObject()
    parser.parse(data)
    native = bytes(parser.data) if parser.data is not None else None
    class_raw = parser.class_name
    if isinstance(class_raw, bytes) and ansi_encoding:
        try:
            class_name = class_raw.rstrip(b"\\x00").decode(ansi_encoding)
        except (LookupError, UnicodeDecodeError):
            class_name = None
    elif isinstance(class_raw, str):
        class_name = class_raw
    else:
        class_name = None

    payload = native
    declared_name = None
    package_fields = {}
    is_package = bool(
        isinstance(class_raw, bytes)
        and class_raw.rstrip(b"\\x00").casefold() == b"package"
    )
    if is_package and native is not None:
        try:
            package = oleobj.OleNativeStream(bindata=native, package=True)
            payload = bytes(package.data) if package.data is not None else None
            filename = getattr(package, "filename", None)
            if isinstance(filename, bytes) and ansi_encoding:
                try:
                    filename = filename.decode(ansi_encoding)
                except (LookupError, UnicodeDecodeError):
                    filename = None
            declared_name = filename if isinstance(filename, str) else None
            package_fields = {
                "source_path": getattr(package, "src_path", None),
                "temp_path": getattr(package, "temp_path", None),
            }
        except Exception as exc:
            package_fields = {"package_parse_error": str(exc)}

    signature = detect_signature(payload) if payload is not None else None
    status = "decoded" if payload is not None else "linked_reference"
    embedded = OleEmbeddedObject(
        storage_path=(),
        raw_blob=data,
        name=declared_name,
        text=class_name,
        payload_blob=payload,
        format_id=signature.format_id if signature else ("ole1_package" if is_package else "ole1"),
        status=status,
        fields={
            "ole1_format_id": parser.format_id,
            "class_name_raw": class_raw,
            "data_size": parser.data_size,
            "is_package": is_package,
            **package_fields,
        },
    )
    return OleParseResult(
        raw_blob=data,
        object_type="OLE1_OBJECT",
        is_ole=True,
        status=status,
        declared_name=declared_name,
        text=class_name,
        format_id=embedded.format_id,
        payload_blob=payload,
        objects=[embedded],
        metadata={"ole1_format_id": parser.format_id, "class_name_raw": class_raw},
    )
