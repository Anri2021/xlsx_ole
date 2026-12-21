"""Lossless CFB/OLE parser; optional olefile dependency is loaded lazily."""
import io
from .model import OleParseResult,StreamRecord
from .signatures import detect_signature
CFB_MAGIC=bytes.fromhex("D0CF11E0A1B11AE1")
def parse_ole(raw,*,registry=None,ansi_encoding=None,include_stream_blobs=True):
    raw=bytes(raw); sig=detect_signature(raw); is_cfb=raw.startswith(CFB_MAGIC)
    if not is_cfb:
        if sig: return OleParseResult(raw,"EMBEDDED_FILE",False,"not_ole",format_id=sig.format_id,payload_blob=raw)
        return OleParseResult(raw,"UNKNOWN",False,"opaque_file")
    try: import olefile
    except ImportError: return OleParseResult(raw,"OLE",True,"opaque",errors=["Install olefile to enumerate CFB streams"])
    streams=[]; errors=[]
    try:
        with olefile.OleFileIO(io.BytesIO(raw)) as ole:
            for path in ole.listdir(streams=True,storages=False):
                try:
                    data=ole.openstream(path).read()
                    streams.append(StreamRecord(tuple(path),len(data),data if include_stream_blobs else None))
                except Exception as exc: errors.append(f"{'/'.join(path)}: {exc}")
        return OleParseResult(raw,"OLE",True,"opaque",streams=streams,errors=errors)
    except Exception as exc: return OleParseResult(raw,"OLE",True,"invalid_ole",errors=[str(exc)])
