#!/usr/bin/env python3
"""Generate and benchmark a large standard XLSX package without loading it whole."""
from __future__ import annotations

import argparse
import json
import platform
import tempfile
import time
import zipfile
from pathlib import Path
from typing import Any

try:
    import resource
except ImportError:  # pragma: no cover - Windows
    resource = None


_CONTENT_TYPES = b"""<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>"""
_ROOT_RELS = b"""<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"""
_WORKBOOK = b"""<?xml version="1.0" encoding="UTF-8"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets>
</workbook>"""
_WORKBOOK_RELS = b"""<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
</Relationships>"""


def write_synthetic_xlsx(
    path: Path, rows: int, *, shared_strings: bool = False
) -> None:
    """Write a valid workbook using streaming ZIP member writers.

    shared_strings=True creates one unique shared-string value per row, which
    exercises the disk-backed Shared Strings lookup when the table exceeds its
    configured memory threshold.
    """
"
    path.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(
        path, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=1
    ) as archive:
        content_types = _CONTENT_TYPES
        workbook_rels = _WORKBOOK_RELS
        if shared_strings:
            content_types = content_types.replace(
                b"</Types>",
                b'<Override PartName="/xl/sharedStrings.xml" '
                b'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>'
                b"</Types>",
            )
            workbook_rels = workbook_rels.replace(
                b"</Relationships>",
                b'<Relationship Id="rId2" '
                b'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" '
                b'Target="sharedStrings.xml"/></Relationships>',
            )
        archive.writestr("[Content_Types].xml", content_types)
        archive.writestr("_rels/.rels", _ROOT_RELS)
        archive.writestr("xl/workbook.xml", _WORKBOOK)
        archive.writestr("xl/_rels/workbook.xml.rels", workbook_rels)
        if shared_strings:
            strings_info = zipfile.ZipInfo("xl/sharedStrings.xml")
            strings_info.compress_type = zipfile.ZIP_DEFLATED
            with archive.open(strings_info, "w") as strings:
                strings.write(
                    b'<?xml version="1.0" encoding="UTF-8"?>'
                    b'<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
                    + f'count="{rows}" uniqueCount="{rows}">'.encode("ascii")
                )
                for index in range(1, rows + 1):
                    strings.write(f"<si><t>row-{index}</t></si>".encode("ascii"))
                strings.write(b"</sst>")
        sheet_info = zipfile.ZipInfo("xl/worksheets/sheet1.xml")
        sheet_info.compress_type = zipfile.ZIP_DEFLATED
        with archive.open(sheet_info, "w") as sheet:
            sheet.write(
                b'<?xml version="1.0" encoding="UTF-8"?>'
                b'<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
                b"<sheetData>"
            )
            for index in range(1, rows + 1):
                sheet.write(
                    (
                        f'<row r="{index}">'
                        (
                            f'<c r="A{index}" t="s"><v>{index - 1}</v></c>'
                            if shared_strings
                            else f'<c r="A{index}" t="inlineStr"><is><t>row-{index}</t></is></c>'
                        )
                        f'<c r="B{index}"><v>{index}</v></c>'
                        f"</row>"
                    ).encode("ascii")
                )
            sheet.write(b"</sheetData></worksheet>")


def peak_rss_megabytes() -> float | None:
    if resource is None:
        return None
    value = resource.getrusage(resource.RUSAGE_SELF).ru_maxrss
    if platform.system() == "Darwin":
        return round(value / (1024 * 1024), 2)
    return round(value / 1024, 2)


def run_benchmark(args: argparse.Namespace, workbook: Path) -> dict[str, Any]:
    from xlsxflow import InventoryOptions, read_xlsx_arrow

    started = time.perf_counter()
    options = InventoryOptions(
        max_worksheet_xml_size=args.max_worksheet_xml_size,
        max_shared_strings_size=args.max_shared_strings_size,
        include_package_part_blobs=not args.shared_strings,
    )
    with read_xlsx_arrow(
        workbook,
        options=options,
        storage=args.storage,
        source_storage=args.source_storage,
        batch_size=args.batch_size,
        staging_directory=args.staging_directory,
    ) as catalog:
        relation = catalog.tables["cells"]
        cell_rows = relation.row_count if hasattr(relation, "row_count") else relation.num_rows
        report = catalog.report
        result = {
            "rows_generated": args.rows,
            "cell_rows": cell_rows,
            "reported_cells": report.cell_count,
            "source_size_bytes": report.source_size_bytes,
            "storage": args.storage,
            "source_storage": args.source_storage,
            "batch_size": args.batch_size,
            "max_worksheet_xml_size": args.max_worksheet_xml_size,
            "shared_strings": args.shared_strings,
            "max_shared_strings_size": args.max_shared_strings_size,
        }
    result["elapsed_seconds"] = round(time.perf_counter() - started, 3)
    result["peak_rss_megabytes"] = peak_rss_megabytes()
    return result


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--rows", type=int, default=250_000)
    parser.add_argument("--storage", choices=("memory", "parquet"), default="parquet")
    parser.add_argument("--source-storage", choices=("memory", "file"), default="file")
    parser.add_argument("--batch-size", type=int, default=32_768)
    parser.add_argument(
        "--shared-strings",
        action="store_true",
        help="Generate one unique shared-string value per row instead of inline strings",
    )
    parser.add_argument(
        "--max-shared-strings-size",
        type=int,
        default=None,
        help="Optional uncompressed sharedStrings.xml size cap (default: total package budget)",
    )
    parser.add_argument(
        "--max-worksheet-xml-size",
        type=int,
        default=None,
        help="Optional uncompressed size cap per worksheet XML part (default: total package budget)",
    )
    parser.add_argument("--staging-directory", type=Path)
    parser.add_argument("--output-xlsx", type=Path)
    args = parser.parse_args()

    if args.rows < 1:
        parser.error("--rows must be positive")
    if args.batch_size < 1:
        parser.error("--batch-size must be positive")
    if args.max_worksheet_xml_size is not None and args.max_worksheet_xml_size < 1:
        parser.error("--max-worksheet-xml-size must be positive")
    if args.max_shared_strings_size is not None and args.max_shared_strings_size < 1:
        parser.error("--max-shared-strings-size must be positive")

    if args.output_xlsx is not None:
        workbook = args.output_xlsx.expanduser()
        write_synthetic_xlsx(workbook, args.rows, shared_strings=args.shared_strings)
        result = run_benchmark(args, workbook)
    else:
        with tempfile.TemporaryDirectory(prefix="xlsxflow-benchmark-") as directory:
            workbook = Path(directory) / "synthetic.xlsx"
            write_synthetic_xlsx(workbook, args.rows, shared_strings=args.shared_strings)
            result = run_benchmark(args, workbook)

    print(json.dumps(result, indent=2, sort_keys=True))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
