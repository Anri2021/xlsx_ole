"""Reference SQLite ArrowSink adapter for xlsxflow.

This is an example destination adapter, not a dependency of the core library.
"""
from __future__ import annotations

import sqlite3
from datetime import date, datetime, time
from typing import Any

from xlsxflow import DatabaseContract, TargetCapabilities, TargetContract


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


def _sqlite_type(logical_type: Any) -> str:
    if not isinstance(logical_type, str) or logical_type not in _SQLITE_TYPES:
        raise TypeError(
            f"SQLite reference adapter does not support nested/parameterized Arrow type "
            f"{logical_type!r}; use a native adapter or declare a JSON field"
        )
    return _SQLITE_TYPES[logical_type]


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
            sql_type = _sqlite_type(column.logical_type)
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
            expected_type = _sqlite_type(column.logical_type)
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

        actual_primary_key = [
            row[1] for row in sorted(actual, key=lambda item: item[5]) if row[5]
        ]
        expected_primary_key = list(relation.primary_key)
        if actual_primary_key != expected_primary_key:
            raise ValueError(
                f"existing SQLite table {relation.name!r} has primary key "
                f"{actual_primary_key}; target contract requires {expected_primary_key}"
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


class SQLiteDatabaseSink:
    """DatabaseArrowSink adapter for DatabaseContract.

    Entity collections and relationship edges are stored as SQLite tables.
    Declared unique keys and relationship cardinalities are enforced with
    SQLite unique indexes; the full logical contract remains available here
    for adapters that choose a different physical representation.
    """

    def __init__(self, connection: sqlite3.Connection) -> None:
        self._inner = SQLiteArrowSink(connection)
        self.connection = connection
        self._contract: DatabaseContract | None = None

    def capabilities(self) -> TargetCapabilities:
        """Describe the exact logical features this reference adapter enforces."""
        return TargetCapabilities(
            adapter_id="sqlite-reference",
            supported_model_kinds=frozenset({
                "relational", "document", "graph", "key_value", "columnar", "hybrid",
            }),
            supported_logical_types=frozenset(_SQLITE_TYPES),
            supported_relationship_cardinalities=frozenset({
                "one_to_one", "one_to_many", "many_to_one", "many_to_many",
            }),
            supports_primary_keys=True,
            supports_unique_constraints=True,
            supports_referential_integrity=True,
            supports_transactions=True,
            supports_source_preservation=True,
        )

    def begin(self, source: Any, contract: DatabaseContract) -> None:
        if not isinstance(contract, DatabaseContract):
            raise TypeError("contract must be a DatabaseContract")
        if self._contract is not None:
            raise RuntimeError("SQLiteDatabaseSink transaction is already active")
        self._inner.begin(source, contract.to_target_contract())
        self._contract = contract
        try:
            for entity in contract.entities:
                for index, fields in enumerate(entity.unique_constraints):
                    self._create_unique_index(entity.name, fields, f"entity_{index}")
            for relationship in contract.relationships:
                source_columns = tuple(f"source_{name}" for name in relationship.source_key)
                target_columns = tuple(f"target_{name}" for name in relationship.target_key)
                if relationship.cardinality in {"one_to_one", "many_to_one"}:
                    self._create_unique_index(
                        relationship.name, source_columns, "source_cardinality"
                    )
                if relationship.cardinality in {"one_to_one", "one_to_many"}:
                    self._create_unique_index(
                        relationship.name, target_columns, "target_cardinality"
                    )
                self._create_relationship_integrity_triggers(relationship)
        except Exception:
            self._inner.rollback()
            self._contract = None
            raise

    def _create_unique_index(
        self, relation: str, columns: tuple[str, ...], suffix: str
    ) -> None:
        index_name = f"_xlsxflow_uq_{relation}_{suffix}"
        columns_sql = ", ".join(_quote(column) for column in columns)
        self.connection.execute(
            f"CREATE UNIQUE INDEX IF NOT EXISTS {_quote(index_name)} "
            f"ON {_quote(relation)} ({columns_sql})"
        )
        metadata = self.connection.execute(
            "SELECT tbl_name, sql FROM sqlite_master WHERE type = 'index' AND name = ?",
            (index_name,),
        ).fetchone()
        if metadata is None or metadata[0] != relation:
            raise ValueError(
                f"existing SQLite index {index_name!r} is not attached to {relation!r}"
            )
        index_list = self.connection.execute(
            f"PRAGMA index_list({_quote(relation)})"
        ).fetchall()
        index_info = next((item for item in index_list if item[1] == index_name), None)
        if index_info is None or not bool(index_info[2]) or bool(index_info[4]):
            raise ValueError(
                f"existing SQLite index {index_name!r} must be a full unique index"
            )
        actual_columns = [
            row[2] for row in self.connection.execute(
                f"PRAGMA index_info({_quote(index_name)})"
            ).fetchall()
        ]
        if actual_columns != list(columns):
            raise ValueError(
                f"existing SQLite index {index_name!r} has columns {actual_columns}; "
                f"contract requires {list(columns)}"
            )

    def _contract_entity(self, name: str) -> Any:
        assert self._contract is not None
        for entity in self._contract.entities:
            if entity.name == name:
                return entity
        raise KeyError(f"database contract has no entity named {name!r}")

    def _replace_trigger(self, name: str, statement: str) -> None:
        """Replace a trigger owned by this adapter inside the active savepoint."""
        self.connection.execute(f"DROP TRIGGER IF EXISTS {_quote(name)}")
        self.connection.execute(statement)

    def _create_relationship_integrity_triggers(self, relationship: Any) -> None:
        """Enforce edge endpoint existence and restrict referenced key mutations."""
        endpoints = (
            (
                "source",
                self._contract_entity(relationship.source_entity),
                relationship.source_key,
                tuple(f"source_{name}" for name in relationship.source_key),
            ),
            (
                "target",
                self._contract_entity(relationship.target_entity),
                relationship.target_key,
                tuple(f"target_{name}" for name in relationship.target_key),
            ),
        )
        edge_update_columns = tuple(
            column for _, _, _, columns in endpoints for column in columns
        )
        edge_update_event = "UPDATE OF " + ", ".join(
            _quote(column) for column in edge_update_columns
        )

        # Every edge INSERT/UPDATE must reference an existing source and target.
        for side, entity, entity_keys, edge_columns in endpoints:
            endpoint_exists = " AND ".join(
                f"parent.{_quote(key)} = NEW.{_quote(edge_column)}"
                for key, edge_column in zip(entity_keys, edge_columns)
            )
            for suffix, event in (("insert", "INSERT"), ("update", edge_update_event)):
                name = f"_xlsxflow_fk_{relationship.name}_{side}_{suffix}"
                statement = (
                    f"CREATE TRIGGER {_quote(name)} "
                    f"BEFORE {event} ON {_quote(relationship.name)} "
                    "FOR EACH ROW "
                    f"WHEN NOT EXISTS (SELECT 1 FROM {_quote(entity.name)} AS parent "
                    f"WHERE {endpoint_exists}) "
                    "BEGIN SELECT RAISE(ABORT, 'xlsxflow relationship endpoint does not exist'); END"
                )
                self._replace_trigger(name, statement)

        # An entity key already referenced by an edge cannot be deleted or changed.
        for side, entity, entity_keys, edge_columns in endpoints:
            references_old_key = " AND ".join(
                f"edge.{_quote(edge_column)} = OLD.{_quote(key)}"
                for key, edge_column in zip(entity_keys, edge_columns)
            )
            exists = (
                f"EXISTS (SELECT 1 FROM {_quote(relationship.name)} AS edge "
                f"WHERE {references_old_key})"
            )
            changed = " OR ".join(
                f"NEW.{_quote(key)} IS NOT OLD.{_quote(key)}"
                for key in entity_keys
            )
            triggers = (
                ("delete", "DELETE", "1"),
                (
                    "key_update",
                    "UPDATE OF " + ", ".join(_quote(key) for key in entity_keys),
                    f"({changed})",
                ),
            )
            for suffix, event, guard in triggers:
                name = f"_xlsxflow_fk_{relationship.name}_{side}_{suffix}"
                statement = (
                    f"CREATE TRIGGER {_quote(name)} "
                    f"BEFORE {event} ON {_quote(entity.name)} "
                    "FOR EACH ROW "
                    f"WHEN {guard} AND {exists} "
                    "BEGIN SELECT RAISE(ABORT, 'xlsxflow entity key is referenced by a relationship'); END"
                )
                self._replace_trigger(name, statement)

    def write_batch(self, relation: str, batch: Any) -> None:
        if self._contract is None:
            raise RuntimeError("SQLiteDatabaseSink requires an active transaction")
        self._inner.write_batch(relation, batch)

    def commit(self) -> None:
        if self._contract is None:
            raise RuntimeError("SQLiteDatabaseSink requires an active transaction")
        self._inner.commit()
        self._contract = None

    def rollback(self) -> None:
        self._inner.rollback()
        self._contract = None
