"""Convert a standard XLSX workbook to SQLite through Parquet staging.

Install with:
    python -m pip install -e ".[engine]"

Example:
    python -m examples.xlsx_to_sqlite_parquet input.xlsx output.sqlite
"""
from __future__ import annotations

import argparse
import sqlite3
from pathlib import Path
from typing import Sequence

from examples.sqlite_arrow_sink import SQLiteArrowSink
from xlsxflow import (
    MappingPlan,
    TargetContract,
    read_xlsx_arrow,
    write_datafusion_results,
)


def convert_xlsx_to_sqlite(
    source: str | Path,
    destination: str | Path,
    *,
    batch_size: int = 32_768,
):
    """Convert physical XLSX cell values into a SQLite relation.

    The original workbook is stored byte-for-byte in _xlsxflow_sources.
    Cell and package catalog relations are staged in Parquet and scanned by
    DataFusion; only final Arrow RecordBatches are sent to SQLite.
    """
    target = TargetContract.from_dict({
        "contract_version": "1",
        "relations": [{
            "name": "sheet_cells",
            "columns": [
                {"name": "sheet_name", "type": "utf8", "nullable": False},
                {"name": "cell_ref", "type": "utf8", "nullable": False},
                {"name": "value", "type": "utf8", "nullable": True},
            ],
            "primary_key": ["sheet_name", "cell_ref"],
        }],
    })
    mapping = MappingPlan.from_dict({
        "mapping_version": "1",
        "lossy_conversion_policy": "reject",
        "relations": [{
            "source_relation": "cells",
            "target_relation": "sheet_cells",
            "projections": [
                {"target_column": "sheet_name", "source_column": "sheet_name"},
                {"target_column": "cell_ref", "source_column": "cell_reference"},
                {"target_column": "value", "source_column": "value_text"},
            ],
        }],
    })

    with read_xlsx_arrow(
        source,
        storage="parquet",
        batch_size=batch_size,
    ) as catalog:
        with sqlite3.connect(destination) as connection:
            return write_datafusion_results(
                catalog,
                target,
                mapping,
                SQLiteArrowSink(connection),
                batch_size=batch_size,
            )


def main(argv: Sequence[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Convert standard XLSX physical cell values to SQLite using Parquet staging."
    )
    parser.add_argument("source", type=Path, help="Input XLSX workbook")
    parser.add_argument("destination", type=Path, help="Output SQLite database")
    parser.add_argument(
        "--batch-size",
        type=int,
        default=32_768,
        help="Maximum rows per Arrow/Parquet batch (default: 32768)",
    )
    args = parser.parse_args(argv)
    if args.batch_size < 1:
        parser.error("--batch-size must be positive")
    result = convert_xlsx_to_sqlite(
        args.source, args.destination, batch_size=args.batch_size
    )
    for relation, count in result.row_counts.items():
        print(f"{relation}: {count} rows")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
