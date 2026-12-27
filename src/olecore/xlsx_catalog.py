"""Deprecated compatibility imports; new XLSX code should use xlsxopc."""
from xlsxopc.package_catalog import (
    XlsxCatalogError, XlsxCellRecord, XlsxPackagePart, XlsxRelationshipRecord,
    XlsxStructureRecord, read_xlsx_cells, read_xlsx_package_parts,
    read_xlsx_relationships, read_xlsx_structures,
)
__all__ = [
    "XlsxCatalogError", "XlsxCellRecord", "XlsxPackagePart",
    "XlsxRelationshipRecord", "XlsxStructureRecord", "read_xlsx_cells",
    "read_xlsx_package_parts", "read_xlsx_relationships", "read_xlsx_structures",
]
