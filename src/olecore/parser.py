"""Lossless CFB/OLE parser with opt-in declarative stream decoders."""
import io
from .model import OleParseResult,StreamRecord
from .signatures import detect_signature
CFB_MAGIC=bytes.fromhex("D0CF11E0A1B11AE1")
def _field(value,path):
    for part in path.split("."):
        value=value.get(part) if isinstance(value,dict) else getattr(value,part,None)
    return value
def parse_ole(raw,*,registry=None,ansi_encoding=None,include_stream_blobs=True):
    raw=bytes(raw); sig=detect_signature(raw); is_cfb=raw.startswith(CFB_MAGIC)
    if not is_cfb:
        if sig: return OleParseResult(raw,"EMBEDDED_FILE",False,"not_ole",format_id=sig.format_id,payload_blob=raw)
        return OleParseResult(raw,"UNKNOWN",False,"opaque_file")
    try: import olefile
    except ImportError: return OleParseResult(raw,"OLE",True,"opaque",errors=["Install olefile to enumerate CFB streams"])
    streams=[]; data_by_path={}; errors=[]; parsed_by_format={}
    try:
        with olefile.OleFileIO(io.BytesIO(raw)) as ole:
            for path in ole.listdir(streams=True,storages=False):
                key=tuple(path)
                try:
                    data=ole.openstream(path).read(); data_by_path[key]=data
                    streams.append(StreamRecord(key,len(data),data if include_stream_blobs else None))
                except Exception as exc: errors.append(f"{'/'.join(path)}: {exc}")
        if registry is not None:
            for spec in registry.formats:
                data=data_by_path.get(tuple(spec.stream_path))
                if data is None: continue
                try:
                    parsed=spec.schema.parse(data)
                    if any(_field(parsed,k)!=v for k,v in spec.required_values.items()): continue
                    def text_field(fields):
                        for f in fields:
                            value=_field(parsed,f.path)
                            if value is None: continue
                            if isinstance(value,bytes):
                                try: value=value.decode(f.encoding or ansi_encoding) if (f.encoding or ansi_encoding) else None
                                except UnicodeDecodeError: value=None
                            if isinstance(value,str): return value.rstrip("\x00")
                        return None
                    payload=_field(parsed,spec.payload_field) if spec.payload_field else None
                    if not isinstance(payload,bytes): payload=None
                    parsed_by_format[spec.format_id]={"payload":payload,"name":text_field(spec.name_fields),
                        "text":text_field(spec.text_fields),"priority":spec.priority}
                except Exception: continue
            for decoder in registry.decoders:
                try:
                    result=decoder.decode(data_by_path,parsed_by_format)
                    if result is not None:
                        parsed_by_format[result.format_id]={"payload":result.payload,"name":result.name,
                            "text":result.text,"priority":decoder.priority}
                except Exception as exc: errors.append(f"decoder {decoder.format_id}: {exc}")
        valid=[(k,v) for k,v in parsed_by_format.items() if v.get("payload") is not None]
        if len(valid)==1:
            fmt,item=valid[0]
            return OleParseResult(raw,"OLE",True,"decoded",item.get("name"),item.get("text"),fmt,item["payload"],streams,errors)
        status="ambiguous" if len(valid)>1 else "opaque"
        return OleParseResult(raw,"OLE",True,status,streams=streams,errors=errors)
    except Exception as exc: return OleParseResult(raw,"OLE",True,"invalid_ole",streams=streams,errors=errors+[str(exc)])
