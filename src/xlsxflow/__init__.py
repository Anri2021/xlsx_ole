"""Declarative Arrow-native XLSX conversion and execution tools."""

from .catalog import ArrowCatalog, read_xlsx_arrow
from .database import (
    DatabaseArrowSink, DatabaseContract, EntityContract, RelationshipContract,
    write_database_mapping_results, write_database_plan_results,
)
from .contracts import cue_schema_path, validate_with_cue
from .capabilities import (
    CapabilityIssue, CapabilityReport, TargetCapabilities, TargetCapabilityError,
    check_database_contract_capabilities, require_database_contract_capabilities,
)
from .schema_evolution import SchemaChange, SchemaEvolutionReport, compare_database_contracts
from .dag import (
    ExecutionPlan,
    compile_execution_plan_queries,
    write_execution_plan_results,
)
from .engine import DataFusionEngine
from .model import (
    ArrowSink,
    ColumnContract,
    DataTypeSpec,
    ConversionResult,
    MappingPlan,
    ParquetRelation,
    RelationContract,
    TargetContract,
)
from .pipeline import compile_mapping_queries, write_datafusion_results

__all__ = [
    "ArrowCatalog", "ArrowSink", "ColumnContract", "DataTypeSpec", "ConversionResult",
    "DatabaseArrowSink", "DatabaseContract", "EntityContract", "RelationshipContract",
    "CapabilityIssue", "CapabilityReport", "TargetCapabilities", "TargetCapabilityError",
    "SchemaChange", "SchemaEvolutionReport", "check_database_contract_capabilities",
    "require_database_contract_capabilities", "compare_database_contracts",
    "DataFusionEngine", "ExecutionPlan", "MappingPlan", "ParquetRelation", "RelationContract",
    "TargetContract", "compile_execution_plan_queries", "compile_mapping_queries",
    "cue_schema_path", "read_xlsx_arrow", "validate_with_cue",
    "write_datafusion_results", "write_execution_plan_results",
    "write_database_mapping_results", "write_database_plan_results",
]
