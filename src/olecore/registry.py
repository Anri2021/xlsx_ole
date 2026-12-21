from dataclasses import dataclass,field
from typing import Any,Protocol
from .model import ExtractedContent
@dataclass(frozen=True)
class FieldSpec:
    path:str; encoding:str|None=None
@dataclass
class StreamFormatSpec:
    format_id:str; stream_path:tuple[str,...]; schema:Any
    payload_field:str|None=None; name_fields:tuple[FieldSpec,...]=()
    text_fields:tuple[FieldSpec,...]=(); required_values:dict[str,Any]=field(default_factory=dict)
    priority:int=100
class PayloadDecoder(Protocol):
    format_id:str; priority:int
    def decode(self,streams:dict,parsed:dict)->ExtractedContent|None: ...
class OleFormatRegistry:
    def __init__(self): self._formats=[]; self._decoders=[]
    def register(self,spec):
        if any(x.format_id==spec.format_id for x in self._formats): raise ValueError("duplicate format")
        self._formats.append(spec); self._formats.sort(key=lambda x:x.priority,reverse=True)
    def register_decoder(self,decoder):
        if any(x.format_id==decoder.format_id for x in self._decoders): raise ValueError("duplicate decoder")
        self._decoders.append(decoder); self._decoders.sort(key=lambda x:x.priority,reverse=True)
    @property
    def formats(self): return tuple(self._formats)
    @property
    def decoders(self): return tuple(self._decoders)
