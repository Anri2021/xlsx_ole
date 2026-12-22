"""Declarative extension points for vendor- and application-specific OLE streams.

The CFB reader always builds the generic stream/storage catalog first. This
registry only enriches that catalog; a decoder failure never removes or changes
the original stream bytes.
"""
from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any, Protocol

from .model import ExtractedContent


@dataclass(frozen=True)
class FieldSpec:
    """A dotted path into a parsed schema result, with optional explicit decoding."""

    path: str
    encoding: str | None = None

    def __post_init__(self):
        if not isinstance(self.path, str) or not self.path.strip():
            raise ValueError("FieldSpec.path must be a non-empty dotted path")
        if self.encoding is not None and not isinstance(self.encoding, str):
            raise TypeError("FieldSpec.encoding must be a codec name or None")


@dataclass
class StreamFormatSpec:
    """Parser for one exact stream path, optionally scoped by its parent CLSID."""

    format_id: str
    stream_path: tuple[str, ...]
    schema: Any
    payload_field: str | None = None
    name_fields: tuple[FieldSpec, ...] = ()
    text_fields: tuple[FieldSpec, ...] = ()
    required_values: dict[str, Any] = field(default_factory=dict)
    priority: int = 100
    max_input_bytes: int | None = 16 * 1024 * 1024
    storage_clsid: str | None = None

    def __post_init__(self):
        if not self.format_id or not isinstance(self.format_id, str):
            raise ValueError("format_id must be a non-empty string")
        self.stream_path = tuple(self.stream_path)
        if not self.stream_path or any(not isinstance(part, str) or not part for part in self.stream_path):
            raise ValueError("stream_path must contain one or more non-empty stream names")
        if not callable(getattr(self.schema, "parse", None)):
            raise TypeError("schema must expose parse(bytes)")
        self.name_fields = tuple(self.name_fields)
        self.text_fields = tuple(self.text_fields)
        if any(not isinstance(item, FieldSpec) for item in self.name_fields + self.text_fields):
            raise TypeError("name_fields and text_fields must contain FieldSpec values")
        if self.payload_field is not None and not isinstance(self.payload_field, str):
            raise TypeError("payload_field must be a dotted path or None")
        if not isinstance(self.required_values, dict):
            raise TypeError("required_values must be a mapping")
        if not isinstance(self.priority, int):
            raise TypeError("priority must be an integer")
        if self.max_input_bytes is not None and (
            not isinstance(self.max_input_bytes, int) or self.max_input_bytes < 0
        ):
            raise ValueError("max_input_bytes must be a non-negative integer or None")
        if self.storage_clsid is not None:
            self.storage_clsid = self.storage_clsid.strip("{}").upper()
            if not self.storage_clsid:
                raise ValueError("storage_clsid must be a non-empty CLSID or None")


class PayloadDecoder(Protocol):
    """Protocol for formats whose object is described by several CFB streams.

    Return ExtractedContent even when no opaque payload exists. In that case the
    metadata/text result is retained as a decoded_formats record and as a
    structured OleEmbeddedObject. Set source_streams when only a subset of the
    catalog was used.
    """

    format_id: str
    priority: int

    def decode(
        self,
        streams: dict[tuple[str, ...], bytes],
        parsed: dict[str, dict[str, Any]],
    ) -> ExtractedContent | None: ...


class OleFormatRegistry:
    """A registry for explicit, non-heuristic OLE stream decoders."""

    def __init__(self):
        self._formats: list[StreamFormatSpec] = []
        self._decoders: list[PayloadDecoder] = []

    def _ensure_unique(self, format_id: str) -> None:
        if any(item.format_id == format_id for item in self._formats):
            raise ValueError(f"duplicate format_id: {format_id}")
        if any(item.format_id == format_id for item in self._decoders):
            raise ValueError(f"duplicate format_id: {format_id}")

    def register(self, spec: StreamFormatSpec):
        if not isinstance(spec, StreamFormatSpec):
            raise TypeError("register() expects a StreamFormatSpec")
        self._ensure_unique(spec.format_id)
        self._formats.append(spec)
        self._formats.sort(key=lambda item: item.priority, reverse=True)
        return self

    def register_decoder(self, decoder: PayloadDecoder):
        format_id = getattr(decoder, "format_id", None)
        if not isinstance(format_id, str) or not format_id.strip():
            raise ValueError("decoder must define a non-empty format_id")
        if not callable(getattr(decoder, "decode", None)):
            raise TypeError("decoder must expose decode(streams, parsed)")
        priority = getattr(decoder, "priority", 0)
        if not isinstance(priority, int):
            raise TypeError("decoder.priority must be an integer")
        self._ensure_unique(format_id)
        self._decoders.append(decoder)
        self._decoders.sort(key=lambda item: getattr(item, "priority", 0), reverse=True)
        return self

    @property
    def formats(self) -> tuple[StreamFormatSpec, ...]:
        return tuple(self._formats)

    @property
    def decoders(self) -> tuple[PayloadDecoder, ...]:
        return tuple(self._decoders)

    def __len__(self) -> int:
        return len(self._formats) + len(self._decoders)

