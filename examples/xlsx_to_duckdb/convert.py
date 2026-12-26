"""Small CLI example that composes the olecore XLSX/OLE libraries."""

from __future__ import annotations

import argparse
import json
from dataclasses import asdict

from olecore import convert_xlsx_to_duckdb


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Convert an XLSX workbook and its embedded OLE objects to DuckDB."
    )
    parser.add_argument("xlsx", help="Input .xlsx file")
    parser.add_argument("duckdb", help="Output .duckdb file")
    parser.add_argument(
        "--header-row",
        type=int,
        default=1,
        help="1-based row used to derive column names (default: 1)",
    )
    parser.add_argument(
        "--no-header",
        action="store_true",
        help="Treat every worksheet row as data and use generated column names",
    )
    parser.add_argument(
        "--ansi-encoding",
        help="Explicit legacy ANSI codec for OLE metadata (never guessed)",
    )
    parser.add_argument(
        "--no-stream-blobs",
        action="store_true",
        help="Do not duplicate CFB stream BLOBs in the stream catalog",
    )
    args = parser.parse_args()

    report = convert_xlsx_to_duckdb(
        args.xlsx,
        args.duckdb,
        header_row=None if args.no_header else args.header_row,
        ansi_encoding=args.ansi_encoding,
        include_stream_blobs=not args.no_stream_blobs,
    )
    print(json.dumps(asdict(report), ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
