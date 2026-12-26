"""DuckDB adapter for the standalone xlsxopc library."""
from .export import ConversionReport, convert_xlsx_to_duckdb

__all__ = ["ConversionReport", "convert_xlsx_to_duckdb"]
