from __future__ import annotations
from dataclasses import dataclass, field
from typing import Any
@dataclass(frozen=True)
class SignatureMatch:
    format_id:str; offset:int; signature:bytes; extension:str|None=None
@dataclass
class ExtractedContent:
    format_id:str; payload:bytes|None=None; name:str|None=None; text:str|None=None; fields:dict[str,Any]=field(default_factory=dict)
@dataclass
class StreamRecord:
    path:tuple[str,...]; size:int; blob:bytes|None=None; parse_error:str|None=None
@dataclass
class OleParseResult:
    raw_blob:bytes; object_type:str; is_ole:bool; status:str
    declared_name:str|None=None; text:str|None=None; format_id:str|None=None
    payload_blob:bytes|None=None; streams:list[StreamRecord]=field(default_factory=list); errors:list[str]=field(default_factory=list)
@dataclass(frozen=True)
class CellAddress:
    sheet_name:str; row:int; column:int
@dataclass
class XlsxSheet:
    index:int; name:str; part_name:str
@dataclass
class XlsxOleObject:
    ordinal:int; sheet_name:str; sheet_index:int; row:int|None; column:int|None
    relationship_type:str|None=None; embedding_part:str|None=None; icon_part:str|None=None
    program_id:str|None=None; raw_blob:bytes|None=None; icon_blob:bytes|None=None
    read_error:str|None=None; relationship_id:str|None=None; external_target:str|None=None
    is_external:bool=False; row_offset:int=0; column_offset:int=0; shape_id:str|None=None
    @property
    def cell_address(self):
        return CellAddress(self.sheet_name,self.row,self.column) if self.row and self.column else None
