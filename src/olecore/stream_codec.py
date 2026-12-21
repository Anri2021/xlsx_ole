"""Declarative single-stream build/parse helpers; not a full CFB writer."""
def parse_stream(spec,data):
    parsed=spec.schema.parse(data)
    for key,value in spec.required_values.items():
        if getattr(parsed,key,None)!=value: return None
    return parsed
def build_stream(spec,values):
    data=spec.schema.build(values)
    parsed=parse_stream(spec,data)
    if parsed is None: raise ValueError(f"built stream failed validation for {spec.format_id}")
    return data
class CompoundFileBuilder:
    """Adapter contract for a complete CFB writer (Directory/FAT/MiniFAT)."""
    def build(self,streams): raise NotImplementedError
def build_compound_file(streams,*,builder):
    data=builder.build(streams)
    if not data.startswith(bytes.fromhex("D0CF11E0A1B11AE1")):
        raise ValueError("builder did not return a CFB compound file")
    return data
