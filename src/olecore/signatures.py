from dataclasses import dataclass
from .model import SignatureMatch
@dataclass(frozen=True)
class SignatureSpec:
    format_id:str; signature:bytes; offset:int=0; extension:str|None=None
class SignatureRegistry:
    def __init__(self,specs=()): self._specs=list(specs)
    def register(self,spec,*,replace=False):
        if any(x.format_id==spec.format_id for x in self._specs):
            if not replace: raise ValueError("duplicate signature")
            self._specs=[x for x in self._specs if x.format_id!=spec.format_id]
        self._specs.append(spec)
    def detect(self,data):
        found=[s for s in self._specs if data[s.offset:s.offset+len(s.signature)]==s.signature]
        if not found:return None
        s=max(found,key=lambda x:len(x.signature))
        return SignatureMatch(s.format_id,s.offset,s.signature,s.extension)
DEFAULT_SIGNATURES=SignatureRegistry([
 SignatureSpec("cfb",bytes.fromhex("D0CF11E0A1B11AE1")),
 SignatureSpec("pdf",b"%PDF-",extension=".pdf"),
 SignatureSpec("png",bytes.fromhex("89504E470D0A1A0A"),extension=".png"),
 SignatureSpec("jpeg",bytes.fromhex("FFD8FF"),extension=".jpg"),
 SignatureSpec("zip",bytes.fromhex("504B0304"),extension=".zip")])
def detect_signature(data,registry=DEFAULT_SIGNATURES): return registry.detect(data)
