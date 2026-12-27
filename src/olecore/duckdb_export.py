"""Deprecated compatibility shim; use xlsxduckdb for XLSX conversion."""
from warnings import warn
from xlsxduckdb import ConversionReport, convert_xlsx_to_duckdb as _convert

def convert_xlsx_to_duckdb(*args, **kwargs):
    if kwargs.pop("inspect_ole", False):
        raise ValueError(
            "XLSX conversion does not inspect embedded OLE payloads. "
            "Read the target-part BLOB with xlsxopc, then pass it to olecore.parse_ole."
        )
    warn(
        "Import conversion from xlsxduckdb; olecore.duckdb_export is deprecated.",
        DeprecationWarning, stacklevel=2,
    )
    return _convert(*args, **kwargs)

__all__ = ["ConversionReport", "convert_xlsx_to_duckdb"]
