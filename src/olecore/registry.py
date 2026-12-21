"""Declarative extension points for vendor- and application-specific OLE streams."""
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
        if not self.path or not isinstance(self.path, str):
            raise ValueError("FieldSpec.path must be a non-empty dotted path")
        if self.encoding is not None and not isinstance(self.encoding, str):
            raise TypeError("FieldSpec.encoding must be a codec name or None")


@dataclass
class StreamFormatSpec:
    """Schema for one exact stream in a CFB storage tree."""

    format_id: str
    stream_path: tuple[str, ...]
    schema: Any
    payload_field: str | None = None
    name_fields: tuple[FieldSpec, ...] = ()
    text_fields: tuple[FieldSpec, ...] = ()
    required_values: dict[str, Any] = field(default_factory=dict)
    priority: int = 100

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
        if self.payload_field is not None and not isinstance(self.payload_field, str):
            raise TypeError("payload_field must be a dotted path or None")
        if not isinstance(self.priority, int):
            raise TypeError("priority must be an integer")


class PayloadDecoder(Protocol):
    """Protocol for formats whose object is described by several CFB streams."""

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

    def register(self, spec: StreamFormatSpec):
        if any(item.format_id == spec.format_id for item in self._formats):
            raise ValueError(f"duplicate format_id: {spec.format_id}")
        self._formats.append(spec)
        self._formats.sort(key=lambda item: item.priority, reverse=True)
        return self

    def register_decoder(self, decoder: PayloadDecoder):
        if not getattr(decoder, "format_id", None):
            raise ValueError("decoder must define a non-empty format_id")
        if not callable(getattr(decoder, "decode", None)):
            raise TypeError("decoder must expose decode(streams, parsed)")
        if any(item.format_id == decoder.format_id for item in self._decoders):
            raise ValueError(f"duplicate decoder format_id: {decoder.format_id}")
        self._decoders.append(decoder)
        self._decoders.sort(key=lambda item: getattr(item, "priority", 0), reverse=True)
        return self

    @property
    def formats(self) -> tuple[StreamFormatSpec, ...]:
        return tuple(self._formats)

    @property
    def decoders(self) -> tuple[PayloadDecoder, ...]:
        return tuple(self._decoders)
