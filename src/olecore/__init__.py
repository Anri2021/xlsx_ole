"""Reusable, lossless OLE/CFB and XLSX extraction primitives."""
from .model import (
    CellAddress,
    OleEmbeddedObject,
    OleParseResult,
    SignatureMatch,
    StorageRecord,
    StreamRecord,
    XlsxOleObject,
    XlsxSheet,
)
from .parser import parse_ole
from .ole1 import parse_ole1_object
from .ole_structures import (
    OleStructureError,
    parse_comp_obj,
    parse_ole10native,
    parse_ole_presentation,
    parse_ole_stream,
)
from .xlsx import XlsxManifest, XlsxPackageError, read_xlsx_manifest
from .attachments import read_attachments, read_xlsx_attachments
from .cells import group_by_cell, objects_at
from .signatures import SignatureRegistry, SignatureSpec, detect_signature
from .registry import FieldSpec, OleFormatRegistry, PayloadDecoder, StreamFormatSpec
from .builtin_formats import make_default_registry
from .stream_codec import (
    CfbpyCompoundFileBuilder,
    CompoundFileBuilder,
    OleFileStreamPatcher,
    build_compound_file,
    build_stream,
    parse_stream,
    patch_compound_file,
)

__all__ = [
    "CellAddress", "OleEmbeddedObject", "OleParseResult", "SignatureMatch",
    "StorageRecord", "StreamRecord", "XlsxOleObject", "XlsxSheet", "parse_ole", "parse_ole1_object",
    "OleStructureError", "parse_comp_obj", "parse_ole10native",
    "parse_ole_presentation", "parse_ole_stream",
    "XlsxManifest", "XlsxPackageError", "read_xlsx_manifest",
    "read_attachments", "read_xlsx_attachments", "group_by_cell", "objects_at",
    "SignatureRegistry", "SignatureSpec", "detect_signature",
    "FieldSpec", "OleFormatRegistry", "PayloadDecoder", "StreamFormatSpec",
    "make_default_registry", "parse_stream", "build_stream", "CompoundFileBuilder", "CfbpyCompoundFileBuilder",
    "OleFileStreamPatcher", "build_compound_file", "patch_compound_file",\n    "ConversionReport", "convert_xlsx_to_duckdb",
]
