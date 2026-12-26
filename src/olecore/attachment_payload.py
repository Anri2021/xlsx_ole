"""Select a useful attachment payload without discarding its original OLE container.

The original embedded object always remains available separately as
XlsxOleObject.raw_blob / _internal.attachments.raw_blob. This helper chooses a
single user-facing file payload when a standard parser identifies one; unknown
or multi-payload containers fall back to the exact original embedded bytes.
"""
from __future__ import annotations

from dataclasses import dataclass
from pathlib import PurePosixPath
from typing import Any

from .signatures import detect_signature


@dataclass(frozen=True)
class AttachmentPayload:
    data: bytes | None
    display_name: str | None
    format_id: str | None
    extension: str
    extractor: str
    status: str
    source_stream_path: tuple[str, ...] | None = None


def select_xlsx_attachment_payload(
    attachment: Any,
    parsed: Any,
    *,
    signature_registry=None,
) -> AttachmentPayload:
    """Choose parsed payload, a unique CONTENTS stream, or raw source bytes.

    The function never guesses among multiple candidate payload streams.
    External links are recorded as references and are never fetched.
    """
    if getattr(attachment, "is_external", False):
        return AttachmentPayload(
            data=None,
            display_name=None,
            format_id=None,
            extension=".url",
            extractor="external_relationship",
            status="external_reference",
        )

    raw_blob = getattr(attachment, "raw_blob", None)
    if not isinstance(raw_blob, (bytes, bytearray, memoryview)):
        return AttachmentPayload(
            data=None,
            display_name=None,
            format_id=None,
            extension=".bin",
            extractor="none",
            status="missing_embedding",
        )
    raw_blob = bytes(raw_blob)

    name = getattr(parsed, "declared_name", None) if parsed is not None else None
    format_id = getattr(parsed, "format_id", None) if parsed is not None else None
    selected: bytes | None = None
    extractor = "raw_container"
    status = "raw_preserved"
    source_path = None

    parsed_payload = getattr(parsed, "payload_blob", None) if parsed is not None else None
    if isinstance(parsed_payload, (bytes, bytearray, memoryview)):
        selected = bytes(parsed_payload)
        extractor = "olecore:parsed_payload"
        status = getattr(parsed, "status", "decoded") or "decoded"
        payload_objects = [
            item for item in getattr(parsed, "objects", ())
            if isinstance(getattr(item, "payload_blob", None), (bytes, bytearray, memoryview))
        ]
        if len(payload_objects) == 1:
            source_path = getattr(payload_objects[0], "native_stream_path", None)
            name = name or getattr(payload_objects[0], "name", None)
            format_id = format_id or getattr(payload_objects[0], "format_id", None)

    if selected is None and parsed is not None:
        contents = [
            item for item in getattr(parsed, "streams", ())
            if item.path and item.path[-1].casefold() == "contents"
            and isinstance(item.blob, (bytes, bytearray, memoryview))
        ]
        if len(contents) == 1:
            selected = bytes(contents[0].blob)
            source_path = tuple(contents[0].path)
            extractor = "cfb:CONTENTS"
            status = "contents_stream"
            format_id = format_id or "contents"
        elif len(contents) > 1:
            # Ambiguous CONTENTS streams are not silently selected.
            selected = raw_blob
            extractor = "raw_container"
            status = "ambiguous_contents_streams_raw_preserved"

    if selected is None:
        selected = raw_blob

    signature = detect_signature(selected, registry=signature_registry) if signature_registry else detect_signature(selected)
    extension = signature.extension if signature and signature.extension else ""
    if not extension and name:
        candidate = PurePosixPath(name.replace("\\", "/")).suffix.lower()
        if candidate and len(candidate) <= 16 and candidate[1:].isalnum():
            extension = candidate
    if not extension and selected.startswith(bytes.fromhex("D0CF11E0A1B11AE1")):
        extension = ".ole"
    if not extension:
        extension = ".bin"

    if signature is not None and signature.format_id:
        format_id = format_id or signature.format_id
    if not name:
        icon_blob = getattr(attachment, "icon_blob", None)
        if isinstance(icon_blob, (bytes, bytearray, memoryview)):
            from .emf import extract_emf_caption_name
            name = extract_emf_caption_name(
                bytes(icon_blob),
                expected_extension=extension if extension != ".bin" else None,
            )
    return AttachmentPayload(
        data=selected,
        display_name=name,
        format_id=format_id,
        extension=extension,
        extractor=extractor,
        status=status,
        source_stream_path=tuple(source_path) if source_path else None,
    )
