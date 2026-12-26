"""Unified XLSX OLE extraction and DuckDB conversion command-line application.

Usage:
    python applications/xlsx_to_duckdb/convert.py input.xlsx output_directory
"""
from __future__ import annotations

import argparse
import json
import sys
from dataclasses import asdict
from pathlib import Path

# Permit direct execution from any working directory in a source checkout.
REPOSITORY_ROOT = Path(__file__).resolve().parents[2]
if str(REPOSITORY_ROOT) not in sys.path:
    sys.path.insert(0, str(REPOSITORY_ROOT))

from applications.xlsx_to_duckdb.pipeline import run_conversion


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description=(
            "Extract embedded OLE payloads, create a linked XLSX and CSV map, "
            "and convert the original workbook to DuckDB."
        )
    )
    parser.add_argument("input_xlsx", type=Path, help="Original source .xlsx (never modified)")
    parser.add_argument("output_directory", type=Path, help="Directory for fixed XLSX, CSV, attachments and DuckDB")
    parser.add_argument(
        "--header-row",
        type=int,
        default=1,
        help="1-based header row for analytical DuckDB projections (default: 1)",
    )
    parser.add_argument(
        "--no-header",
        action="store_true",
        help="Treat all worksheet rows as data when creating DuckDB projections",
    )
    parser.add_argument(
        "--ansi-encoding",
        help="Explicit legacy ANSI codec for OLE metadata; encoding is never guessed",
    )
    parser.add_argument(
        "--max-blob-size",
        type=int,
        default=64 * 1024 * 1024,
        help="Maximum size of an embedded package part in bytes (default: 64 MiB)",
    )
    parser.add_argument(
        "--max-entries",
        type=int,
        default=100_000,
        help="Maximum number of ZIP parts in the workbook (default: 100000)",
    )
    parser.add_argument(
        "--max-total-uncompressed",
        type=int,
        default=512 * 1024 * 1024,
        help="Maximum cumulative uncompressed ZIP size in bytes (default: 512 MiB)",
    )
    parser.add_argument(
        "--max-xml-size",
        type=int,
        default=16 * 1024 * 1024,
        help="Maximum XML part size in bytes (default: 16 MiB)",
    )
    parser.add_argument(
        "--max-structure-elements",
        type=int,
        default=2_000_000,
        help="Maximum aggregate XML structure records (default: 2000000)",
    )
    parser.add_argument(
        "--max-projection-cells",
        type=int,
        default=5_000_000,
        help="Maximum aggregate worksheet cells materialized in analytical tables (default: 5000000)",
    )
    parser.add_argument(
        "--max-part-size",
        type=int,
        default=None,
        help="Optional maximum size of an individual XLSX ZIP part catalogued as a BLOB",
    )
    parser.add_argument(
        "--max-stream-bytes",
        type=int,
        default=None,
        help="Optional maximum size of an individual CFB stream",
    )
    parser.add_argument(
        "--max-total-stream-bytes",
        type=int,
        default=None,
        help="Optional aggregate CFB stream read limit per embedded object",
    )
    parser.add_argument(
        "--max-directory-entries",
        type=int,
        default=100_000,
        help="Maximum physical CFB Directory entries per object (default: 100000)",
    )
    parser.add_argument(
        "--no-stream-blobs",
        action="store_true",
        help="Keep CFB stream metadata but do not duplicate stream BLOBs in DuckDB",
    )
    return parser


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    if args.no_header and args.header_row != 1:
        parser.error("--no-header cannot be combined with --header-row")
    try:
        report = run_conversion(
            args.input_xlsx,
            args.output_directory,
            header_row=None if args.no_header else args.header_row,
            ansi_encoding=args.ansi_encoding,
            max_blob_size=args.max_blob_size,
            max_entries=args.max_entries,
            max_total_uncompressed=args.max_total_uncompressed,
            max_xml_size=args.max_xml_size,
            max_structure_elements=args.max_structure_elements,
            max_projection_cells=args.max_projection_cells,
            max_part_size=args.max_part_size,
            max_stream_bytes=args.max_stream_bytes,
            max_total_stream_bytes=args.max_total_stream_bytes,
            max_directory_entries=args.max_directory_entries,
            include_stream_blobs=not args.no_stream_blobs,
        )
    except Exception as exc:
        print(f"ERROR: {type(exc).__name__}: {exc}", file=sys.stderr)
        return 1
    print(json.dumps(asdict(report), ensure_ascii=False, indent=2, default=str))
    return 0 if report.conversion_complete else 2


if __name__ == "__main__":
    raise SystemExit(main())
