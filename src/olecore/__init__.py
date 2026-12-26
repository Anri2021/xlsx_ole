"""Reusable, lossless OLE/CFB and XLSX extraction primitives."""
from .model import (
    CellAddress,
    CfbDirectoryEntry,
    DocumentParseResult,
    DocumentRecord,
    ExtractedContent,
    OleEmbeddedObject,
    OleParseResult,
    SignatureMatch,
    StorageRecord,
    StreamRecord,
    XlsxOleObject,
    XlsxSheet,
    XlsxControl,
)
from .parser import parse_ole
from .cfb import CFB_MAGIC, CfbCatalog, CfbError, catalog_cfb, inspect_cfb_header, read_cfb_catalog
from .document_formats import parse_biff_xls, parse_document, parse_msg, parse_msi, parse_vba
from .duckdb_export import ConversionReport, convert_xlsx_to_duckdb
from .ole1 import parse_ole1_object
from .ole_structures import (
    OleStructureError,
    parse_comp_obj,
    parse_ole10native,
    parse_ole_presentation,
    parse_ole_stream,
)
from .xlsx import XlsxManifest, XlsxPackageError, read_xlsx_manifest, read_xlsx_controls
from .attachments import read_attachments, read_xlsx_attachments
from .attachment_payload import AttachmentPayload, select_xlsx_attachment_payload
from .emf import extract_emf_text, extract_emf_caption_name
from .xlsx_catalog import XlsxCatalogError, XlsxPackagePart, XlsxCellRecord, XlsxStructureRecord, XlsxRelationshipRecord, read_xlsx_package_parts, read_xlsx_cells, read_xlsx_structures, read_xlsx_relationships
from .property_sets import PropertySetError, parse_property_set_stream
from .monikers import parse_moniker
from .biff_drawing import BiffDrawingError, parse_biff_drawing_stream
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
    "CellAddress", "CfbDirectoryEntry", "DocumentParseResult", "DocumentRecord", "ExtractedContent", "OleEmbeddedObject", "OleParseResult", "SignatureMatch",
    "StorageRecord", "StreamRecord", "XlsxOleObject", "XlsxSheet", "XlsxControl", "parse_ole", "parse_ole1_object",
    "OleStructureError", "parse_comp_obj", "parse_ole10native",
    "parse_ole_presentation", "parse_ole_stream",
    "XlsxManifest", "XlsxPackageError", "read_xlsx_manifest", "read_xlsx_controls",
    "read_attachments", "read_xlsx_attachments", "group_by_cell", "objects_at",
    "AttachmentPayload", "select_xlsx_attachment_payload",
    "extract_emf_text", "extract_emf_caption_name",
    "XlsxCatalogError", "XlsxPackagePart", "XlsxCellRecord", "XlsxStructureRecord", "XlsxRelationshipRecord",
    "read_xlsx_package_parts", "read_xlsx_cells", "read_xlsx_structures", "read_xlsx_relationships",
    "SignatureRegistry", "SignatureSpec", "detect_signature",
    "FieldSpec", "OleFormatRegistry", "PayloadDecoder", "StreamFormatSpec",
    "make_default_registry", "parse_stream", "build_stream", "CompoundFileBuilder", "CfbpyCompoundFileBuilder",
    "OleFileStreamPatcher", "build_compound_file", "patch_compound_file",
    "parse_document", "parse_msg", "parse_msi", "parse_biff_xls", "parse_vba",
    "PropertySetError", "parse_property_set_stream", "parse_moniker",
    "BiffDrawingError", "parse_biff_drawing_stream",
    "ConversionReport", "convert_xlsx_to_duckdb",
    "CFB_MAGIC", "CfbCatalog", "CfbError", "catalog_cfb", "inspect_cfb_header", "read_cfb_catalog",
]
