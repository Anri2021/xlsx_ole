"""Declarative, Arrow-native XLSX conversion planning and execution."""

from .catalog import ArrowCatalog, read_xlsx_arrow
from .contracts import cue_schema_path, validate_with_cue
from .engine import DataFusionEngine
from .model import (
    ArrowSink,
    ColumnContract,
    ConversionResult,
    MappingPlan,
    RelationContract,
    TargetContract,
)
from .pipeline import compile_mapping_queries, write_datafusion_results

__all__ = [
    "ArrowCatalog", "ArrowSink", "ColumnContract", "ConversionResult",
    "DataFusionEngine", "MappingPlan", "RelationContract", "TargetContract",
    "compile_mapping_queries", "cue_schema_path", "read_xlsx_arrow",
    "validate_with_cue", "write_datafusion_results",
]
