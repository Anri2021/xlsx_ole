"""Standalone XLSX-to-DuckDB application built on the reusable olecore library."""

from .pipeline import ApplicationReport, run_conversion

__all__ = ["ApplicationReport", "run_conversion"]
