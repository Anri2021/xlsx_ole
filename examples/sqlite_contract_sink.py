"""Small SQLite reference adapter for the database-neutral xlsxcontract."""
from __future__ import annotations
import base64
import json
import sqlite3
from dataclasses import asdict
from datetime import date, datetime
from pathlib import Path

from xlsxcontract import (
    CONTRACT_VERSION, PackagePartRecord, SourceRecord, write_xlsx_inventory,
)

class SQLiteCatalogSink:
    def __init__(self, connection: sqlite3.Connection):
        self.connection = connection
        self.connection.executescript("""
            CREATE TABLE IF NOT EXISTS sources(
                source_id TEXT PRIMARY KEY, contract_version TEXT NOT NULL,
                file_name TEXT, byte_size INTEGER, sha256 TEXT NOT NULL, raw_blob BLOB NOT NULL
            );
            CREATE TABLE IF NOT EXISTS package_parts(
                source_id TEXT NOT NULL, part_name TEXT NOT NULL,
                content_type TEXT, byte_size INTEGER NOT NULL, compressed_size INTEGER NOT NULL,
                crc32 INTEGER NOT NULL, sha256 TEXT, read_status TEXT NOT NULL,
                read_error TEXT, raw_blob BLOB,
                PRIMARY KEY(source_id, part_name),
                FOREIGN KEY(source_id) REFERENCES sources(source_id)
            );
            CREATE TABLE IF NOT EXISTS catalog_records(
                source_id TEXT NOT NULL, record_type TEXT NOT NULL, record_id TEXT NOT NULL,
                payload_json TEXT NOT NULL, record_blob BLOB,
                PRIMARY KEY(source_id, record_type, record_id),
                FOREIGN KEY(source_id) REFERENCES sources(source_id)
            );
        """)

    def begin(self, source: SourceRecord) -> None:
        self.connection.execute("BEGIN")
        self.connection.execute(
            "INSERT INTO sources VALUES (?,?,?,?,?,?)",
            (source.source_id, CONTRACT_VERSION, source.file_name, source.byte_size, source.sha256, source.raw_blob),
        )

    def write(self, record) -> None:
        if isinstance(record, PackagePartRecord):
            self.connection.execute(
                "INSERT INTO package_parts VALUES (?,?,?,?,?,?,?,?,?,?)",
                (record.source_id, record.part_name, record.content_type, record.byte_size,
                 record.compressed_size, record.crc32, record.sha256, record.read_status,
                 record.read_error, record.raw_blob),
            )
            return
        payload = asdict(record)
        blob = payload.pop("raw_blob", None)
        record_type = type(record).__name__
        record_id = _record_id(record)
        self.connection.execute(
            "INSERT INTO catalog_records VALUES (?,?,?,?,?)",
            (record.source_id, record_type, record_id,
             json.dumps(payload, default=_json_default, ensure_ascii=False, sort_keys=True), blob),
        )

    def commit(self) -> None:
        self.connection.commit()

    def rollback(self) -> None:
        self.connection.rollback()

def _record_id(record) -> str:
    for field in ("object_id", "control_id", "diagnostic_id"):
        value = getattr(record, field, None)
        if value is not None:
            return str(value)
    if hasattr(record, "sheet_id") and hasattr(record, "sheet_index"):
        return str(record.sheet_index)
    value = getattr(record, "part_name", None)
    if value is not None:
        return str(value)
    if hasattr(record, "relationship_part"):
        return f"{record.relationship_part}#{record.ordinal}"
    if hasattr(record, "sheet_part") and hasattr(record, "cell_reference"):
        return f"{record.sheet_part}!{record.cell_reference}"
    if hasattr(record, "source_part") and hasattr(record, "ordinal"):
        return f"{record.source_part}#{record.ordinal}"
    if hasattr(record, "container_part") and hasattr(record, "directory_id"):
        return f"{record.container_part}#directory:{record.directory_id}"
    if hasattr(record, "container_part") and hasattr(record, "path"):
        return f"{record.container_part}#{type(record).__name__}:{'/'.join(record.path)}"
    return str(getattr(record, "sheet_index", "record"))

def _json_default(value):
    if isinstance(value, bytes):
        return {"$base64": base64.b64encode(value).decode("ascii")}
    if isinstance(value, (datetime, date)):
        return value.isoformat()
    if isinstance(value, tuple):
        return list(value)
    raise TypeError(f"Cannot JSON-encode {type(value).__name__}")

def main() -> None:
    import argparse
    parser = argparse.ArgumentParser(description="Import XLSX through xlsxcontract into SQLite.")
    parser.add_argument("input_xlsx")
    parser.add_argument("destination_db")
    args = parser.parse_args()
    with sqlite3.connect(args.destination_db) as connection:
        sink = SQLiteCatalogSink(connection)
        report = write_xlsx_inventory(args.input_xlsx, sink)
        print(report)

if __name__ == "__main__":
    main()
