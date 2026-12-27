"""Generic CFB/OLE inspection and standard record readers."""
from .model import CfbDirectoryEntry, OleEmbeddedObject, OleParseResult, SignatureMatch, StorageRecord, StreamRecord
from .parser import parse_ole
from .cfb import CFB_MAGIC, CfbCatalog, CfbError, catalog_cfb, inspect_cfb_header, read_cfb_catalog
from .ole1 import parse_ole1_object
from .ole_structures import OleStructureError, parse_comp_obj, parse_ole10native, parse_ole_presentation, parse_ole_stream
from .property_sets import PropertySetError, parse_property_set_stream
from .monikers import parse_moniker
from .signatures import SignatureRegistry, SignatureSpec, detect_signature
from .stream_codec import CfbpyCompoundFileBuilder, CompoundFileBuilder, OleFileStreamPatcher, build_compound_file, build_stream, parse_stream, patch_compound_file

__all__ = [
    "CfbDirectoryEntry", "OleEmbeddedObject", "OleParseResult", "SignatureMatch",
    "StorageRecord", "StreamRecord", "parse_ole", "CFB_MAGIC", "CfbCatalog",
    "CfbError", "catalog_cfb", "inspect_cfb_header", "read_cfb_catalog",
    "parse_ole1_object", "OleStructureError", "parse_comp_obj", "parse_ole10native",
    "parse_ole_presentation", "parse_ole_stream", "PropertySetError",
    "parse_property_set_stream", "parse_moniker", "SignatureRegistry",
    "SignatureSpec", "detect_signature", "CfbpyCompoundFileBuilder",
    "CompoundFileBuilder", "OleFileStreamPatcher", "build_compound_file",
    "build_stream", "parse_stream", "patch_compound_file",
]
