"""Database-neutral contract for streaming XLSX inventory records to a sink."""
from .model import (
    CONTRACT_VERSION, CatalogRecord, CatalogSink, CellRecord, CfbContainerRecord,
    CfbDirectoryRecord, CfbStorageRecord, CfbStreamRecord, ControlRecord,
    DiagnosticRecord, EmbeddedObjectRecord, InventoryOptions, InventoryReport,
    PackagePartRecord, RelationshipRecord, SheetRecord, SourceRecord, StructureRecord,
)
from .xlsx import write_xlsx_inventory

__all__ = [
    "CONTRACT_VERSION", "CatalogRecord", "CatalogSink", "CellRecord",
    "CfbContainerRecord", "CfbDirectoryRecord", "CfbStorageRecord", "CfbStreamRecord",
    "ControlRecord", "DiagnosticRecord", "EmbeddedObjectRecord",
    "InventoryOptions", "InventoryReport", "PackagePartRecord",
    "RelationshipRecord", "SheetRecord", "SourceRecord", "StructureRecord",
    "write_xlsx_inventory",
]
