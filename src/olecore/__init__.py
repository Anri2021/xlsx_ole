"""Reusable OLE/XLSX parsing and mapping primitives."""
from .model import CellAddress,OleParseResult,XlsxOleObject,XlsxSheet
from .parser import parse_ole
from .xlsx import XlsxManifest,XlsxPackageError,read_xlsx_manifest
from .attachments import read_attachments
from .cells import group_by_cell,objects_at
from .signatures import SignatureRegistry,SignatureSpec,detect_signature
from .registry import FieldSpec,OleFormatRegistry,PayloadDecoder,StreamFormatSpec
__all__=["CellAddress","OleParseResult","XlsxOleObject","XlsxSheet","parse_ole",
"XlsxManifest","XlsxPackageError","read_xlsx_manifest","read_attachments",
"group_by_cell","objects_at","SignatureRegistry","SignatureSpec","detect_signature",
"FieldSpec","OleFormatRegistry","PayloadDecoder","StreamFormatSpec"]
