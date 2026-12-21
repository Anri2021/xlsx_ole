from dataclasses import dataclass
@dataclass
class TabularObject:
    id:int; type:str; name:str|None; text:str|None; icon:bytes|None
    blob:bytes|None; payload_blob:bytes|None; format:str|None; parse_status:str
def map_attachment(obj,parsed,object_id):
    return TabularObject(object_id,"OLE",parsed.declared_name or obj.program_id,
        parsed.text or obj.program_id,obj.icon_blob,obj.raw_blob,parsed.payload_blob,
        parsed.format_id,parsed.status)
