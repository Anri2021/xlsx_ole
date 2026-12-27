"""Deprecated compatibility imports; new XLSX code should use xlsxopc."""
from xlsxopc.manifest import XlsxManifest, XlsxPackageError, read_xlsx_controls, read_xlsx_manifest
from xlsxopc.model import CellAddress, XlsxControl, XlsxOleObject, XlsxSheet
__all__ = ["CellAddress", "XlsxControl", "XlsxManifest", "XlsxOleObject", "XlsxPackageError", "XlsxSheet", "read_xlsx_controls", "read_xlsx_manifest"]
