"""Reference SQLite ArrowSink adapter for xlsxflow.

This is an example destination adapter, not a dependency of the core library.
"""
from __future__ import annotations

import sqlite3
from datetime import date, datetime, time
from typing import Any

from xlsxflow import TargetContract


_SQLITE_TYPES = {
    "bool": "INTEGER",
    "int8": "INTEGER",
    "int16": "INTEGER",
    "int32": "INTEGER",
    "int64": "INTEGER",
    "uint8": "INTEGER",
    "uint16": "INTEGER",
    "uint32": "INTEGER",
    "uint64": "INTEGER",
    "float32": "REAL",
    "float64": "REAL",
    "utf8": "TEXT",
    "binary": "BLOB",
    "date32": "TEXT",
    "timestamp": "TEXT",
    "json": "TEXT",
}


def _quote(identifier: str) -> str:
    # TargetContract has already restricted names to simple identifiers.
    return '"' + identifier.replace('"', '""') + '"'


def _sqlite_value(value: Any) -> Any:
    if isinstance(value, (date, datetime, time)):
        return value.isoformat()
    return value


class SQLiteArrowSink:
    """Small transactional ArrowSink backed by a caller-owned sqlite3 connection.

    The adapter persists the original XLSX source and writes one target table
    per TargetContract relation. It verifies existing table shape rather than
    silently changing an incompatible schema.
    """

    def __init__(self, connection: sqlite3.Connection) -> None:
        if not isinstance(connection, sqlite3.Connection):
            raise TypeError("connection must be a sqlite3.Connection")
        self.connection = connection
        self._target: TargetContract | None = None
        self._active = False
        self._savepoint = "_xlsxflow_import"

    def begin(self, source: Any, target: TargetContract) -> None:
        if self._active:
            raise RuntimeError("SQLiteArrowSink transaction is already active")
        if self.connection.in_transaction:
            raise RuntimeError(
                "SQLiteArrowSink requires a connection without an active transaction"
            )
        if not isinstance(target, TargetContract):
            raise TypeError("target must be a TargetContract")
        if any(relation.name == "_xlsxflow_sources" for relation in target.relations):
            raise ValueError("target relation name '_xlsxflow_sources' is reserved")

        self.connection.execute(f"SAVEPOINT {self._savepoint}")
        self._active = True
        try:
            self._target = target
            self.connection.execute(
                """CREATE TABLE IF NOT EXISTS _xlsxflow_sources (
                    source_id TEXT PRIMARY KEY,
                    file_name TEXT,
                    byte_size INTEGER NOT NULL,
                    sha256 TEXT NOT NULL,
                    raw_blob BLOB NOT NULL
                )"""
            )
            self._persist_source(source)
            for relation in target.relations:
                self._ensure_relation(relation)
        except Exception:
            self.rollback()
            raise

    def _persist_source(self, source: Any) -> None:
        """Persist the exact source, streaming file-backed snapshots when supported."""
        insert = """INSERT OR REPLACE INTO _xlsxflow_sources
            (source_id, file_name, byte_size, sha256, raw_blob)
            VALUES (?, ?, ?, ?, ?)"""
        parameters = (source.source_id, source.file_name, source.byte_size, source.sha256)

        if source.raw_blob is not None:
            self.connection.execute(insert, (*parameters, source.raw_blob))
            return

        blob_open = getattr(self.connection, "blobopen", None)
        if source.source_path is not None and callable(blob_open):
            cursor = self.connection.execute(
                """INSERT OR REPLACE INTO _xlsxflow_sources
                   (source_id, file_name, byte_size, sha256, raw_blob)
                   VALUES (?, ?, ?, ?, zeroblob(?))""",
                (*parameters, source.byte_size),
            )
            rowid = cursor.lastrowid
            with blob_open("_xlsxflow_sources", "raw_blob", rowid, readonly=False) as blob:
                for chunk in source.iter_chunks():
                    blob.write(chunk)
            return

        # Python 3.10 and older SQLite builds without incremental BLOB I/O.
        self.connection.execute(insert, (*parameters, source.read_bytes()))

    def _ensure_relation(self, relation: Any) -> None:
        definitions = []
        for column in relation.columns:
            sql_type = _SQLITE_TYPES[column.logical_type]
            nullable = "" if column.nullable else " NOT NULL"
            definitions.append(f"{_quote(column.name)} {sql_type}{nullable}")
        if relation.primary_key:
            keys = ", ".join(_quote(key) for key in relation.primary_key)
            definitions.append(f"PRIMARY KEY ({keys})")
        ddl = (
            f"CREATE TABLE IF NOT EXISTS {_quote(relation.name)} "
            f"({', '.join(definitions)})"
        )
        self.connection.execute(ddl)

        actual = self.connection.execute(
            f"PRAGMA table_info({_quote(relation.name)})"
        ).fetchall()
        expected_names = [column.name for column in relation.columns]
        actual_names = [row[1] for row in actual]
        if actual_names != expected_names:
            raise ValueError(
                f"existing SQLite table {relation.name!r} has columns "
                f"{actual_names}; target contract requires {expected_names}"
            )
        for column, row in zip(relation.columns, actual):
            expected_type = _SQLITE_TYPES[column.logical_type]
            actual_type = str(row[2]).upper()
            if actual_type != expected_type:
                raise TypeError(
                    f"existing SQLite column {relation.name}.{column.name} "
                    f"has type {actual_type}; expected {expected_type}"
                )
            actual_not_null = bool(row[3]) or bool(row[5])
            if not column.nullable and not actual_not_null:
                raise ValueError(
                    f"existing SQLite column {relation.name}.{column.name} "
                    "must be NOT NULL"
                )

    def write_batch(self, relation: str, batch: Any) -> None:
        self._require_active()
        assert self._target is not None
        target = self._target.relation(relation)
        self._target.validate_batch(relation, batch)
        if batch.num_rows == 0:
            return
        names = [column.name for column in target.columns]
        columns_sql = ", ".join(_quote(name) for name in names)
        placeholders = ", ".join("?" for _ in names)
        sql = (
            f"INSERT INTO {_quote(relation)} ({columns_sql}) "
            f"VALUES ({placeholders})"
        )
        rows = [
            tuple(_sqlite_value(row.get(name)) for name in names)
            for row in batch.to_pylist()
        ]
        self.connection.executemany(sql, rows)

    def commit(self) -> None:
        self._require_active()
        self.connection.execute(f"RELEASE SAVEPOINT {self._savepoint}")
        self._active = False
        self._target = None

    def rollback(self) -> None:
        if not self._active:
            return
        try:
            self.connection.execute(f"ROLLBACK TO SAVEPOINT {self._savepoint}")
        finally:
            self.connection.execute(f"RELEASE SAVEPOINT {self._savepoint}")
            self._active = False
            self._target = None

    def _require_active(self) -> None:
        if not self._active or self._target is None:
            raise RuntimeError("SQLiteArrowSink requires an active transaction")
