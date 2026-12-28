from __future__ import annotations

from io import BytesIO
from types import SimpleNamespace
import shutil
import zipfile
import xml.etree.ElementTree as ET

import pytest

from xlsxflow import (
    ExecutionPlan,
    MappingPlan,
    TargetContract,
    compile_execution_plan_queries,
    compile_mapping_queries,
    cue_schema_path,
)


REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"


def _target():
    return TargetContract.from_dict({
        "contract_version": "1",
        "relations": [{
            "name": "sheet_cells",
            "columns": [
                {"name": "sheet_name", "type": "utf8", "nullable": False},
                {"name": "cell_ref", "type": "utf8", "nullable": False},
                {"name": "value", "type": "utf8"},
            ],
            "primary_key": ["sheet_name", "cell_ref"],
        }],
    })


def _minimal_xlsx() -> tuple[bytes, bytes]:
    opaque_payload = b"opaque embedded bytes\x00\xff"
    entries = {
        "[Content_Types].xml": b"""<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
          <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
          <Default Extension="xml" ContentType="application/xml"/>
          <Default Extension="bin" ContentType="application/octet-stream"/>
          <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
          <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
        </Types>""",
        "_rels/.rels": f"""<Relationships xmlns="{REL_NS}">
          <Relationship Id="rRoot" Type="{R_NS}/officeDocument" Target="xl/workbook.xml"/>
        </Relationships>""".encode(),
        "xl/workbook.xml": f"""<workbook xmlns="{MAIN_NS}" xmlns:r="{R_NS}">
          <sheets><sheet name="Data" sheetId="1" r:id="rSheet"/></sheets>
        </workbook>""".encode(),
        "xl/_rels/workbook.xml.rels": f"""<Relationships xmlns="{REL_NS}">
          <Relationship Id="rSheet" Type="{R_NS}/worksheet" Target="worksheets/sheet1.xml"/>
        </Relationships>""".encode(),
        "xl/worksheets/sheet1.xml": f"""<worksheet xmlns="{MAIN_NS}" xmlns:r="{R_NS}">
          <sheetData><row r="1"><c r="A1"><v>17</v></c></row></sheetData>
          <oleObjects><oleObject progId="Package" shapeId="1025" r:id="rOle"/></oleObjects>
        </worksheet>""".encode(),
        "xl/worksheets/_rels/sheet1.xml.rels": f"""<Relationships xmlns="{REL_NS}">
          <Relationship Id="rOle" Type="{R_NS}/oleObject" Target="../embeddings/object.bin"/>
        </Relationships>""".encode(),
        "xl/embeddings/object.bin": opaque_payload,
    }
    output = BytesIO()
    with zipfile.ZipFile(output, "w", compression=zipfile.ZIP_DEFLATED) as archive:
        for name, data in entries.items():
            archive.writestr(name, data)
    return output.getvalue(), opaque_payload



def _many_cells_xlsx(row_count: int = 5) -> tuple[bytes, bytes]:
    source_bytes, opaque_payload = _minimal_xlsx()
    with zipfile.ZipFile(BytesIO(source_bytes), "r") as source_archive:
        entries = {
            name: source_archive.read(name)
            for name in source_archive.namelist()
        }

    worksheet = ET.fromstring(entries["xl/worksheets/sheet1.xml"])
    sheet_data = next(
        node for node in worksheet
        if node.tag.rsplit("}", 1)[-1] == "sheetData"
    )
    sheet_data.clear()
    for row_index in range(1, row_count + 1):
        row_node = ET.SubElement(sheet_data, f"{{{MAIN_NS}}}row", {"r": str(row_index)})
        cell = ET.SubElement(row_node, f"{{{MAIN_NS}}}c", {"r": f"A{row_index}"})
        value = ET.SubElement(cell, f"{{{MAIN_NS}}}v")
        value.text = str(row_index * 10)
    entries["xl/worksheets/sheet1.xml"] = ET.tostring(
        worksheet, encoding="utf-8", xml_declaration=True
    )

    output = BytesIO()
    with zipfile.ZipFile(output, "w", compression=zipfile.ZIP_DEFLATED) as target_archive:
        for name, payload in entries.items():
            target_archive.writestr(name, payload)
    return output.getvalue(), opaque_payload

def _dag_plan():
    return {
        "plan_version": "1",
        "nodes": [
            {"id": "scan_customers", "op": "scan", "relation": "customers"},
            {"id": "scan_orders", "op": "scan", "relation": "orders"},
            {
                "id": "joined",
                "op": "join",
                "left": "scan_customers",
                "right": "scan_orders",
                "kind": "inner",
                "on": [{"left_column": "id", "right_column": "customer_id"}],
                "select": [
                    {"name": "customer", "side": "left", "column": "name"},
                    {"name": "amount", "side": "right", "column": "total"},
                ],
            },
            {
                "id": "projected",
                "op": "project",
                "input": "joined",
                "columns": [
                    {"name": "customer", "expr": {"column": "customer"}},
                    {"name": "amount", "expr": {"column": "amount"}},
                ],
            },
            {
                "id": "filtered",
                "op": "filter",
                "input": "projected",
                "predicate": {
                    "op": "gt",
                    "args": [{"column": "amount"}, {"literal": 20}],
                },
            },
            {
                "id": "grouped",
                "op": "aggregate",
                "input": "filtered",
                "group_by": [{"name": "customer", "expr": {"column": "customer"}}],
                "measures": [
                    {"name": "total_amount", "function": "sum", "expr": {"column": "amount"}}
                ],
            },
            {
                "id": "ordered",
                "op": "sort",
                "input": "grouped",
                "order_by": [{"column": "total_amount", "direction": "desc"}],
            },
            {"id": "top_customers", "op": "limit", "input": "ordered", "limit": 10},
        ],
        "outputs": [{"relation": "customer_totals", "node": "top_customers"}],
    }


def test_target_contract_rejects_duplicates_and_invalid_types():
    with pytest.raises(ValueError, match="duplicate target column"):
        TargetContract.from_dict({
            "contract_version": "1",
            "relations": [{
                "name": "t",
                "columns": [
                    {"name": "id", "type": "int64"},
                    {"name": "id", "type": "utf8"},
                ],
            }],
        })
    with pytest.raises(ValueError, match="unsupported logical type"):
        TargetContract.from_dict({
            "contract_version": "1",
            "relations": [{
                "name": "t",
                "columns": [{"name": "id", "type": "object"}],
            }],
        })


def test_mapping_compiles_to_stable_sql_with_escaped_literals():
    tables = {
        "cells": SimpleNamespace(column_names=["sheet_name", "cell_reference", "value_text"])
    }
    mapping = MappingPlan.from_dict({
        "mapping_version": "1",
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
    sql = compile_mapping_queries(tables, _target(), mapping)["sheet_cells"]
    assert sql == (
        'SELECT "sheet_name" AS "sheet_name", '
        '"cell_reference" AS "cell_ref", '
        '"value_text" AS "value" FROM "cells"'
    )


def test_mapping_rejects_unmapped_target_columns():
    tables = {"cells": SimpleNamespace(column_names=["value"])}
    mapping = MappingPlan.from_dict({
        "mapping_version": "1",
        "relations": [{
            "source_relation": "cells",
            "target_relation": "sheet_cells",
            "projections": [{"target_column": "value", "source_column": "value"}],
        }],
    })
    with pytest.raises(ValueError, match="must map every target column"):
        compile_mapping_queries(tables, _target(), mapping)


def test_mapping_cast_must_match_target_logical_type():
    tables = {"cells": SimpleNamespace(column_names=["source_value"])}
    mapping = MappingPlan.from_dict({
        "mapping_version": "1",
        "relations": [{
            "source_relation": "cells",
            "target_relation": "sheet_cells",
            "projections": [
                {"target_column": "sheet_name", "source_column": "source_value"},
                {"target_column": "cell_ref", "source_column": "source_value"},
                {"target_column": "value", "source_column": "source_value", "cast_to": "int64"},
            ],
        }],
    })
    with pytest.raises(ValueError, match="must match its target contract type"):
        compile_mapping_queries(tables, _target(), mapping)


def test_execution_plan_compiles_multiple_relational_operators_to_dag_ctes():
    tables = {
        "customers": SimpleNamespace(column_names=["id", "name"]),
        "orders": SimpleNamespace(column_names=["customer_id", "total"]),
    }
    target = TargetContract.from_dict({
        "contract_version": "1",
        "relations": [{
            "name": "customer_totals",
            "columns": [
                {"name": "customer", "type": "utf8"},
                {"name": "total_amount", "type": "int64"},
            ],
        }],
    })
    queries = compile_execution_plan_queries(tables, target, _dag_plan())
    sql = queries["customer_totals"]
    assert 'INNER JOIN "scan_orders"' in sql
    assert "WHERE" in sql and "SUM(" in sql
    assert "GROUP BY" in sql and "ORDER BY" in sql and "LIMIT 10" in sql


def test_execution_plan_rejects_cycles_missing_inputs_and_unsafe_expressions():
    cycle = {
        "plan_version": "1",
        "nodes": [
            {"id": "a", "op": "filter", "input": "b", "predicate": {"literal": True}},
            {"id": "b", "op": "filter", "input": "a", "predicate": {"literal": True}},
        ],
        "outputs": [{"relation": "out", "node": "a"}],
    }
    with pytest.raises(ValueError, match="cycle"):
        ExecutionPlan.from_dict(cycle)

    missing = {
        "plan_version": "1",
        "nodes": [{"id": "a", "op": "filter", "input": "absent", "predicate": {"literal": True}}],
        "outputs": [{"relation": "out", "node": "a"}],
    }
    with pytest.raises(ValueError, match="missing inputs"):
        ExecutionPlan.from_dict(missing)

    tables = {"cells": SimpleNamespace(column_names=["value"])}
    target = TargetContract.from_dict({
        "contract_version": "1",
        "relations": [{"name": "out", "columns": [{"name": "value", "type": "utf8"}]}],
    })
    injection = {
        "plan_version": "1",
        "nodes": [
            {"id": "source", "op": "scan", "relation": "cells"},
            {
                "id": "filter",
                "op": "filter",
                "input": "source",
                "predicate": {"op": "eq", "args": [
                    {"column": "value"}, {"literal": "x' OR TRUE --"}
                ]},
            },
        ],
        "outputs": [{"relation": "out", "node": "filter"}],
    }
    query = compile_execution_plan_queries(tables, target, injection)["out"]
    assert "x'' OR TRUE --" in query


def test_execution_plan_distinct_and_union_all():
    tables = {
        "a": SimpleNamespace(column_names=["value"]),
        "b": SimpleNamespace(column_names=["value"]),
    }
    target = TargetContract.from_dict({
        "contract_version": "1",
        "relations": [{"name": "values", "columns": [{"name": "value", "type": "utf8"}]}],
    })
    plan = {
        "plan_version": "1",
        "nodes": [
            {"id": "left", "op": "scan", "relation": "a"},
            {"id": "right", "op": "scan", "relation": "b"},
            {"id": "left_distinct", "op": "distinct", "input": "left"},
            {"id": "combined", "op": "union_all", "inputs": ["left_distinct", "right"]},
        ],
        "outputs": [{"relation": "values", "node": "combined"}],
    }
    sql = compile_execution_plan_queries(tables, target, plan)["values"]
    assert "SELECT DISTINCT" in sql and "UNION ALL" in sql


def test_xlsx_contract_options_expose_only_standard_opc_controls():
    from dataclasses import fields

    from xlsxcontract import InventoryOptions

    option_names = {field.name for field in fields(InventoryOptions)}
    assert "include_package_part_blobs" in option_names
    assert "max_structure_elements" in option_names
    assert not any("cfb" in name.lower() or "ole" in name.lower() for name in option_names)


def test_read_xlsx_arrow_catalogs_standard_parts_and_lazily_reads_opaque_payloads():
    pytest.importorskip("pyarrow")
    from xlsxflow import read_xlsx_arrow

    source_bytes, opaque_payload = _minimal_xlsx()
    catalog = read_xlsx_arrow(source_bytes)

    assert catalog.source.raw_blob == source_bytes
    assert catalog.report.complete
    assert catalog.tables["cells"].num_rows == 1
    cell = catalog.tables["cells"].to_pylist()[0]
    assert cell["cell_reference"] == "A1"

    assert "raw_blob" not in catalog.tables["sources"].column_names
    assert "raw_blob" not in catalog.tables["package_parts"].column_names
    assert catalog.read_part_bytes("xl/embeddings/object.bin") == opaque_payload

    objects = catalog.tables["embedded_objects"]
    assert objects.num_rows == 1
    assert "raw_blob" not in objects.column_names
    assert objects.to_pylist()[0]["target_part"] == "xl/embeddings/object.bin"
    with pytest.raises(FileNotFoundError):
        catalog.read_part_bytes("xl/embeddings/missing.bin")


def test_arrow_can_include_package_part_blobs_explicitly():
    pytest.importorskip("pyarrow")
    from xlsxflow import read_xlsx_arrow

    source_bytes, opaque_payload = _minimal_xlsx()
    catalog = read_xlsx_arrow(source_bytes, include_part_blobs=True)
    assert "raw_blob" in catalog.tables["package_parts"].column_names
    part = next(
        row for row in catalog.tables["package_parts"].to_pylist()
        if row["part_name"] == "xl/embeddings/object.bin"
    )
    assert part["raw_blob"] == opaque_payload


def test_cue_schema_resources_are_packaged():
    for name in ("catalog", "target", "mapping", "plan"):
        assert cue_schema_path(name).is_file()
    with pytest.raises(ValueError, match="unknown CUE schema"):
        cue_schema_path("unknown")


def test_cue_cli_validates_target_mapping_and_execution_plan_contracts():
    if shutil.which("cue") is None:
        pytest.skip("CUE CLI is not installed")
    from xlsxflow import validate_with_cue

    target = {
        "contract_version": "1",
        "relations": [{
            "name": "customer_totals",
            "columns": [
                {"name": "customer", "type": "utf8", "nullable": False},
                {"name": "total_amount", "type": "int64", "nullable": False},
            ],
            "primary_key": ["customer"],
        }],
    }
    mapping = {
        "mapping_version": "1",
        "lossy_conversion_policy": "reject",
        "relations": [{
            "source_relation": "cells",
            "target_relation": "customer_totals",
            "projections": [
                {"target_column": "customer", "source_column": "sheet_name"},
                {"target_column": "total_amount", "source_column": "row", "cast_to": "int64"},
            ],
        }],
    }
    validate_with_cue(target, "target", "#TargetContract")
    validate_with_cue(mapping, "mapping", "#MappingPlan")
    validate_with_cue(_dag_plan(), "plan", "#ExecutionPlan")
    invalid_target = {
        "contract_version": "1",
        "relations": [{
            "name": "sheet_cells",
            "columns": [{"name": "cell_ref", "type": "unknown"}],
        }],
    }
    with pytest.raises(ValueError, match="CUE validation failed"):
        validate_with_cue(invalid_target, "target", "#TargetContract")


def test_datafusion_dag_executes_join_filter_project_aggregate_sort_and_limit():
    pytest.importorskip("datafusion")
    import pyarrow as pa

    from xlsxflow import ArrowCatalog, DataFusionEngine, write_execution_plan_results
    from xlsxcontract import InventoryReport, SourceRecord

    source = SourceRecord(
        source_id="source-1", file_name="source.xlsx", byte_size=1,
        sha256="0" * 64, raw_blob=b"x",
    )
    report = InventoryReport(
        source_id="source-1", file_name="source.xlsx", source_size_bytes=1,
        source_sha256="0" * 64, package_part_count=0, sheet_count=0,
        relationship_count=0, cell_count=0, structure_count=0,
        embedded_object_count=0, control_count=0,
        records_written=0, diagnostic_count=0, complete=True, incomplete_reasons=(),
    )
    catalog = ArrowCatalog(
        source=source,
        tables={
            "customers": pa.table({
                "id": pa.array([1, 2], type=pa.int64()),
                "name": ["Ada", "Bob"],
            }),
            "orders": pa.table({
                "customer_id": pa.array([1, 1, 2, 2], type=pa.int64()),
                "total": pa.array([10, 35, 50, 12], type=pa.int64()),
            }),
        },
        report=report,
    )
    target = TargetContract.from_dict({
        "contract_version": "1",
        "relations": [{
            "name": "customer_totals",
            "columns": [
                {"name": "customer", "type": "utf8", "nullable": False},
                {"name": "total_amount", "type": "int64", "nullable": False},
            ],
        }],
    })

    class Sink:
        def __init__(self):
            self.rows = []
            self.started = False
            self.committed = False
            self.rolled_back = False

        def begin(self, received_source, target_contract):
            self.started = True

        def write_batch(self, relation, batch):
            self.rows.extend(batch.to_pylist())

        def commit(self):
            self.committed = True

        def rollback(self):
            self.rolled_back = True
            self.rows.clear()

    sink = Sink()
    result = write_execution_plan_results(
        catalog, target, _dag_plan(), sink, engine=DataFusionEngine()
    )
    assert sink.started and sink.committed and not sink.rolled_back
    assert result.row_counts == {"customer_totals": 2}
    assert sorted(sink.rows, key=lambda row: row["customer"]) == [
        {"customer": "Ada", "total_amount": 35},
        {"customer": "Bob", "total_amount": 50},
    ]
    assert "relations" in result.substrait_plans["customer_totals"]


def test_datafusion_exports_substrait_and_rolls_back_failed_arrow_sink():
    pytest.importorskip("datafusion")
    import pyarrow as pa

    from xlsxflow import ArrowCatalog, DataFusionEngine, write_datafusion_results
    from xlsxcontract import InventoryReport, SourceRecord

    source = SourceRecord(
        source_id="source-1", file_name="source.xlsx", byte_size=1,
        sha256="0" * 64, raw_blob=b"x",
    )
    report = InventoryReport(
        source_id="source-1", file_name="source.xlsx", source_size_bytes=1,
        source_sha256="0" * 64, package_part_count=0, sheet_count=0,
        relationship_count=0, cell_count=0, structure_count=0,
        embedded_object_count=0, control_count=0,
        records_written=0, diagnostic_count=0, complete=True, incomplete_reasons=(),
    )
    catalog = ArrowCatalog(
        source=source,
        tables={"cells": pa.table({
            "sheet_name": ["Data", "Data"],
            "cell_reference": ["A1", "A2"],
            "value_text": ["17", "23"],
        })},
        report=report,
    )
    target = _target()
    mapping = MappingPlan.from_dict({
        "mapping_version": "1",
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

    class Sink:
        def __init__(self):
            self.started = False
            self.committed = False
            self.rolled_back = False

        def begin(self, received_source, target_contract):
            self.started = True

        def write_batch(self, relation, batch):
            raise RuntimeError("target write failed")

        def commit(self):
            self.committed = True

        def rollback(self):
            self.rolled_back = True

    sink = Sink()
    with pytest.raises(RuntimeError, match="target write failed"):
        write_datafusion_results(
            catalog, target, mapping, sink, engine=DataFusionEngine()
        )
    assert sink.started and sink.rolled_back and not sink.committed


def test_sqlite_arrow_sink_persists_source_and_target_rows_transactionally():
    pytest.importorskip("datafusion")
    import sqlite3

    from xlsxflow import read_xlsx_arrow, write_datafusion_results
    from examples.sqlite_arrow_sink import SQLiteArrowSink

    source_bytes, _ = _minimal_xlsx()
    catalog = read_xlsx_arrow(source_bytes)
    target = TargetContract.from_dict({
        "contract_version": "1",
        "relations": [{
            "name": "cell_values",
            "columns": [
                {"name": "cell_ref", "type": "utf8", "nullable": False},
                {"name": "value", "type": "utf8"},
            ],
            "primary_key": ["cell_ref"],
        }],
    })
    mapping = MappingPlan.from_dict({
        "mapping_version": "1",
        "relations": [{
            "source_relation": "cells",
            "target_relation": "cell_values",
            "projections": [
                {"target_column": "cell_ref", "source_column": "cell_reference"},
                {"target_column": "value", "source_column": "value_raw"},
            ],
        }],
    })

    with sqlite3.connect(":memory:") as connection:
        result = write_datafusion_results(
            catalog, target, mapping, SQLiteArrowSink(connection)
        )
        assert result.row_counts == {"cell_values": 1}
        stored_source = connection.execute(
            "SELECT sha256, raw_blob FROM _xlsxflow_sources"
        ).fetchone()
        assert stored_source[1] == source_bytes
        stored_cell = connection.execute(
            "SELECT cell_ref, value FROM cell_values"
        ).fetchone()
        assert stored_cell == ("A1", "17")


def test_sqlite_arrow_sink_rolls_back_source_schema_and_rows_after_failure():
    pytest.importorskip("datafusion")
    import sqlite3

    from xlsxflow import ExecutionPlan, read_xlsx_arrow, write_execution_plan_results
    from examples.sqlite_arrow_sink import SQLiteArrowSink

    source_bytes, _ = _minimal_xlsx()
    catalog = read_xlsx_arrow(source_bytes)
    target = TargetContract.from_dict({
        "contract_version": "1",
        "relations": [{
            "name": "cell_values",
            "columns": [
                {"name": "cell_reference", "type": "utf8", "nullable": False},
                {"name": "value_raw", "type": "utf8"},
            ],
            "primary_key": ["cell_reference"],
        }],
    })
    plan = ExecutionPlan.from_dict({
        "plan_version": "1",
        "nodes": [
            {"id": "cells", "op": "scan", "relation": "cells"},
            {"id": "duplicate_rows", "op": "union_all", "inputs": ["cells", "cells"]},
            {
                "id": "target_shape",
                "op": "project",
                "input": "duplicate_rows",
                "columns": [
                    {"name": "cell_reference", "expr": {"column": "cell_reference"}},
                    {"name": "value_raw", "expr": {"column": "value_raw"}},
                ],
            },
        ],
        "outputs": [{"relation": "cell_values", "node": "target_shape"}],
    })

    with sqlite3.connect(":memory:") as connection:
        with pytest.raises(sqlite3.IntegrityError):
            write_execution_plan_results(
                catalog, target, plan, SQLiteArrowSink(connection)
            )
        remaining = connection.execute(
            "SELECT name FROM sqlite_master WHERE type='table' "
            "AND name IN ('_xlsxflow_sources', 'cell_values')"
        ).fetchall()
        assert remaining == []


def test_arrow_default_omits_part_blobs_even_when_inventory_options_are_supplied():
    pytest.importorskip("pyarrow")
    from xlsxcontract import InventoryOptions
    from xlsxflow import read_xlsx_arrow

    source_bytes, _ = _minimal_xlsx()
    catalog = read_xlsx_arrow(source_bytes, options=InventoryOptions(max_entries=100))
    assert "raw_blob" not in catalog.tables["package_parts"].column_names


def test_parquet_staged_catalog_registers_disk_relations_and_runs_datafusion(tmp_path):
    pytest.importorskip("datafusion")
    import sqlite3
    from pathlib import Path

    from xlsxflow import ParquetRelation, read_xlsx_arrow, write_datafusion_results
    from examples.sqlite_arrow_sink import SQLiteArrowSink

    source_bytes, opaque_payload = _many_cells_xlsx(row_count=5)
    staged_path = None
    with read_xlsx_arrow(
        source_bytes,
        storage="parquet",
        batch_size=2,
        staging_directory=tmp_path,
    ) as catalog:
        assert catalog.storage == "parquet"
        assert catalog.report.complete
        assert catalog.source.raw_blob == source_bytes
        assert isinstance(catalog.tables["cells"], ParquetRelation)
        assert "raw_blob" not in catalog.tables["package_parts"].column_names
        assert "raw_blob" not in catalog.tables["sources"].column_names
        staged_path = Path(catalog.tables["cells"].path)
        assert staged_path.is_file()
        assert catalog.tables["cells"].row_count == 5
        import pyarrow.parquet as pq
        assert pq.read_metadata(staged_path).num_row_groups == 3
        assert catalog.read_part_bytes("xl/embeddings/object.bin") == opaque_payload

        target = TargetContract.from_dict({
            "contract_version": "1",
            "relations": [{
                "name": "cell_values",
                "columns": [
                    {"name": "cell_ref", "type": "utf8", "nullable": False},
                    {"name": "value", "type": "utf8"},
                ],
                "primary_key": ["cell_ref"],
            }],
        })
        mapping = MappingPlan.from_dict({
            "mapping_version": "1",
            "relations": [{
                "source_relation": "cells",
                "target_relation": "cell_values",
                "projections": [
                    {"target_column": "cell_ref", "source_column": "cell_reference"},
                    {"target_column": "value", "source_column": "value_raw"},
                ],
            }],
        })

        with sqlite3.connect(":memory:") as connection:
            result = write_datafusion_results(
                catalog, target, mapping, SQLiteArrowSink(connection)
            )
            assert result.row_counts == {"cell_values": 5}
            assert connection.execute(
                "SELECT cell_ref, value FROM cell_values"
            ).fetchone() == ("A1", "10")
            assert connection.execute(
                "SELECT raw_blob FROM _xlsxflow_sources"
            ).fetchone()[0] == source_bytes
            assert connection.execute(
                "SELECT count(*) FROM cell_values"
            ).fetchone()[0] == 5

    assert staged_path is not None
    assert not staged_path.exists()


def test_parquet_staging_rejects_invalid_batch_size_and_storage(tmp_path):
    from xlsxflow import read_xlsx_arrow

    source_bytes, _ = _minimal_xlsx()
    with pytest.raises(ValueError, match="storage must be"):
        read_xlsx_arrow(source_bytes, storage="unknown")
    with pytest.raises(ValueError, match="batch_size must be"):
        read_xlsx_arrow(source_bytes, storage="parquet", batch_size=0)


def test_mapping_rejects_non_finite_numeric_literals():
    tables = {"cells": SimpleNamespace(column_names=["value"])}
    target = TargetContract.from_dict({
        "contract_version": "1",
        "relations": [{
            "name": "numbers",
            "columns": [{"name": "result", "type": "float64"}],
        }],
    })
    mapping = MappingPlan.from_dict({
        "mapping_version": "1",
        "relations": [{
            "source_relation": "cells",
            "target_relation": "numbers",
            "projections": [{"target_column": "result", "literal": float("nan")}],
        }],
    })
    with pytest.raises(ValueError, match="must be finite"):
        compile_mapping_queries(tables, target, mapping)


def test_execution_plan_topological_sort_handles_deep_graphs_without_recursion():
    nodes = [{"id": "n0", "op": "scan", "relation": "cells"}]
    for index in range(1, 2500):
        nodes.append({
            "id": f"n{index}",
            "op": "filter",
            "input": f"n{index - 1}",
            "predicate": {"literal": True},
        })
    plan = ExecutionPlan.from_dict({
        "plan_version": "1",
        "nodes": nodes,
        "outputs": [{"relation": "out", "node": "n2499"}],
    })
    ordered = plan.topological_nodes()
    assert len(ordered) == 2500
    assert ordered[0]["id"] == "n0"
    assert ordered[-1]["id"] == "n2499"


def test_mapping_rejects_output_schema_mismatch_for_empty_result_before_sink_begin():
    pytest.importorskip("datafusion")
    import pyarrow as pa

    from xlsxflow import ArrowCatalog, DataFusionEngine, write_datafusion_results
    from xlsxcontract import InventoryReport, SourceRecord

    source = SourceRecord(
        source_id="empty-source", file_name="empty.xlsx", byte_size=1,
        sha256="0" * 64, raw_blob=b"x",
    )
    report = InventoryReport(
        source_id="empty-source", file_name="empty.xlsx", source_size_bytes=1,
        source_sha256="0" * 64, package_part_count=0, sheet_count=0,
        relationship_count=0, cell_count=0, structure_count=0,
        embedded_object_count=0, control_count=0,
        records_written=0, diagnostic_count=0, complete=True, incomplete_reasons=(),
    )
    catalog = ArrowCatalog(
        source=source,
        tables={"cells": pa.table({"value": pa.array([], type=pa.int64())})},
        report=report,
    )
    target = TargetContract.from_dict({
        "contract_version": "1",
        "relations": [{
            "name": "out",
            "columns": [{"name": "value", "type": "utf8"}],
        }],
    })
    mapping = MappingPlan.from_dict({
        "mapping_version": "1",
        "relations": [{
            "source_relation": "cells",
            "target_relation": "out",
            "projections": [{"target_column": "value", "source_column": "value"}],
        }],
    })

    class Sink:
        started = False

        def begin(self, source, target):
            self.started = True

        def write_batch(self, relation, batch):
            raise AssertionError("empty result must not write batches")

        def commit(self):
            raise AssertionError("invalid schema must not commit")

        def rollback(self):
            raise AssertionError("schema validation occurs before begin")

    sink = Sink()
    with pytest.raises(TypeError, match="Arrow type mismatch"):
        write_datafusion_results(
            catalog, target, mapping, sink, engine=DataFusionEngine()
        )
    assert not sink.started


def test_dag_rejects_output_schema_mismatch_for_empty_result_before_sink_begin():
    pytest.importorskip("datafusion")
    import pyarrow as pa

    from xlsxflow import ArrowCatalog, DataFusionEngine, write_execution_plan_results
    from xlsxcontract import InventoryReport, SourceRecord

    source = SourceRecord(
        source_id="empty-source", file_name="empty.xlsx", byte_size=1,
        sha256="0" * 64, raw_blob=b"x",
    )
    report = InventoryReport(
        source_id="empty-source", file_name="empty.xlsx", source_size_bytes=1,
        source_sha256="0" * 64, package_part_count=0, sheet_count=0,
        relationship_count=0, cell_count=0, structure_count=0,
        embedded_object_count=0, control_count=0,
        records_written=0, diagnostic_count=0, complete=True, incomplete_reasons=(),
    )
    catalog = ArrowCatalog(
        source=source,
        tables={"cells": pa.table({"value": pa.array([], type=pa.int64())})},
        report=report,
    )
    target = TargetContract.from_dict({
        "contract_version": "1",
        "relations": [{
            "name": "out",
            "columns": [{"name": "value", "type": "utf8"}],
        }],
    })
    plan = ExecutionPlan.from_dict({
        "plan_version": "1",
        "nodes": [
            {"id": "source_rows", "op": "scan", "relation": "cells"},
            {
                "id": "filtered_rows",
                "op": "filter",
                "input": "source_rows",
                "predicate": {"literal": True},
            },
        ],
        "outputs": [{"relation": "out", "node": "filtered_rows"}],
    })

    class Sink:
        started = False

        def begin(self, source, target):
            self.started = True

        def write_batch(self, relation, batch):
            raise AssertionError("empty result must not write batches")

        def commit(self):
            raise AssertionError("invalid schema must not commit")

        def rollback(self):
            raise AssertionError("schema validation occurs before begin")

    sink = Sink()
    with pytest.raises(TypeError, match="Arrow type mismatch"):
        write_execution_plan_results(
            catalog, target, plan, sink, engine=DataFusionEngine()
        )
    assert not sink.started


def test_database_contract_models_graph_and_lowers_entities_and_edges():
    from xlsxflow import DatabaseContract

    contract = DatabaseContract.from_dict({
        "contract_version": "1",
        "model_kind": "graph",
        "entities": [{
            "name": "Person",
            "fields": [
                {"name": "id", "type": "int64", "nullable": False},
                {"name": "name", "type": "utf8", "nullable": False},
                {"name": "profile", "type": "json"},
            ],
            "primary_key": ["id"],
        }],
        "relationships": [{
            "name": "knows",
            "source_entity": "Person",
            "target_entity": "Person",
            "source_key": ["id"],
            "target_key": ["id"],
            "cardinality": "many_to_many",
            "direction": "undirected",
            "attributes": [{"name": "since", "type": "int32"}],
        }],
    })
    target = contract.to_target_contract()
    assert [relation.name for relation in target.relations] == ["Person", "knows"]
    assert [column.name for column in target.relation("knows").columns] == [
        "source_id", "target_id", "since",
    ]
    assert target.relation("Person").primary_key == ("id",)
    assert contract.model_kind == "graph"


def test_database_contract_validates_relationship_references_and_key_types():
    from xlsxflow import DatabaseContract

    value = {
        "contract_version": "1",
        "model_kind": "relational",
        "entities": [
            {"name": "Left", "fields": [{"name": "id", "type": "int64", "nullable": False}], "primary_key": ["id"]},
            {"name": "Right", "fields": [{"name": "id", "type": "utf8", "nullable": False}], "primary_key": ["id"]},
        ],
        "relationships": [{
            "name": "links",
            "source_entity": "Left",
            "target_entity": "Right",
            "source_key": ["id"],
            "target_key": ["id"],
            "cardinality": "many_to_many",
        }],
    }
    with pytest.raises(TypeError, match="key type mismatch"):
        DatabaseContract.from_dict(value)

    value["relationships"][0]["target_entity"] = "Missing"
    with pytest.raises(ValueError, match="unknown target entity"):
        DatabaseContract.from_dict(value)


def test_database_contract_cue_schema_validates_graph_model():
    if shutil.which("cue") is None:
        pytest.skip("CUE CLI is not installed")
    from xlsxflow import validate_with_cue

    value = {
        "contract_version": "1",
        "model_kind": "graph",
        "entities": [{
            "name": "Person",
            "fields": [{"name": "id", "type": "int64", "nullable": False}],
            "primary_key": ["id"],
        }],
        "relationships": [{
            "name": "knows",
            "source_entity": "Person",
            "target_entity": "Person",
            "source_key": ["id"],
            "target_key": ["id"],
            "cardinality": "many_to_many",
            "direction": "undirected",
        }],
    }
    validate_with_cue(value, "database", "#DatabaseContract")


def test_database_dag_sink_receives_logical_graph_contract_and_arrow_relations():
    pytest.importorskip("datafusion")
    import pyarrow as pa

    from xlsxflow import (
        ArrowCatalog, DatabaseContract, DataFusionEngine, write_database_plan_results,
    )
    from xlsxcontract import InventoryReport, SourceRecord

    source = SourceRecord(
        source_id="graph-source", file_name="graph.xlsx", byte_size=1,
        sha256="0" * 64, raw_blob=b"x",
    )
    report = InventoryReport(
        source_id="graph-source", file_name="graph.xlsx", source_size_bytes=1,
        source_sha256="0" * 64, package_part_count=0, sheet_count=0,
        relationship_count=0, cell_count=0, structure_count=0,
        embedded_object_count=0, control_count=0,
        records_written=0, diagnostic_count=0, complete=True, incomplete_reasons=(),
    )
    catalog = ArrowCatalog(
        source=source,
        tables={
            "people": pa.table({
                "id": pa.array([1, 2], type=pa.int64()),
                "name": ["Ada", "Bob"],
            }),
            "friendships": pa.table({
                "source_id": pa.array([1], type=pa.int64()),
                "target_id": pa.array([2], type=pa.int64()),
                "since": pa.array([2020], type=pa.int32()),
            }),
        },
        report=report,
    )
    contract = DatabaseContract.from_dict({
        "contract_version": "1",
        "model_kind": "graph",
        "entities": [{
            "name": "Person",
            "fields": [
                {"name": "id", "type": "int64", "nullable": False},
                {"name": "name", "type": "utf8", "nullable": False},
            ],
            "primary_key": ["id"],
        }],
        "relationships": [{
            "name": "knows",
            "source_entity": "Person",
            "target_entity": "Person",
            "source_key": ["id"],
            "target_key": ["id"],
            "cardinality": "many_to_many",
            "direction": "directed",
            "attributes": [{"name": "since", "type": "int32"}],
        }],
    })
    plan = {
        "plan_version": "1",
        "nodes": [
            {"id": "person_rows", "op": "scan", "relation": "people"},
            {"id": "edge_rows", "op": "scan", "relation": "friendships"},
            {
                "id": "edge_shape",
                "op": "project",
                "input": "edge_rows",
                "columns": [
                    {"name": "source_id", "expr": {"column": "source_id"}},
                    {"name": "target_id", "expr": {"column": "target_id"}},
                    {"name": "since", "expr": {"column": "since"}},
                ],
            },
        ],
        "outputs": [
            {"relation": "Person", "node": "person_rows"},
            {"relation": "knows", "node": "edge_shape"},
        ],
    }

    class Sink:
        def __init__(self):
            self.contract = None
            self.rows = {}

        def begin(self, received_source, database_contract):
            assert received_source.source_id == "graph-source"
            self.contract = database_contract

        def write_batch(self, relation, batch):
            self.rows.setdefault(relation, []).extend(batch.to_pylist())

        def commit(self):
            pass

        def rollback(self):
            self.rows.clear()

    sink = Sink()
    result = write_database_plan_results(
        catalog, contract, plan, sink, engine=DataFusionEngine()
    )
    assert sink.contract is contract
    assert result.row_counts == {"Person": 2, "knows": 1}
    assert sink.rows["knows"] == [
        {"source_id": 1, "target_id": 2, "since": 2020}
    ]


def test_database_contract_requires_relationships_to_reference_candidate_keys():
    from xlsxflow import DatabaseContract

    value = {
        "contract_version": "1",
        "model_kind": "relational",
        "entities": [
            {
                "name": "Source",
                "fields": [
                    {"name": "id", "type": "int64", "nullable": False},
                    {"name": "external_id", "type": "utf8", "nullable": False},
                    {"name": "unindexed_name", "type": "utf8", "nullable": False},
                ],
                "primary_key": ["id"],
                "unique_constraints": [["external_id"]],
            },
            {
                "name": "Target",
                "fields": [
                    {"name": "id", "type": "int64", "nullable": False},
                    {"name": "external_id", "type": "utf8", "nullable": False},
                ],
                "primary_key": ["id"],
                "unique_constraints": [["external_id"]],
            },
        ],
        "relationships": [{
            "name": "by_external_id",
            "source_entity": "Source",
            "target_entity": "Target",
            "source_key": ["external_id"],
            "target_key": ["external_id"],
            "cardinality": "many_to_one",
        }],
    }
    contract = DatabaseContract.from_dict(value)
    assert contract.relationships[0].source_key == ("external_id",)

    value["relationships"][0]["source_key"] = ["unindexed_name"]
    value["relationships"][0]["target_key"] = ["unindexed_name"]
    with pytest.raises(ValueError, match="source_key must reference a declared"):
        DatabaseContract.from_dict(value)


def test_file_backed_source_snapshot_parses_from_disk_and_is_cleaned_up(tmp_path, monkeypatch):
    pytest.importorskip("pyarrow")
    from pathlib import Path

    from xlsxflow import read_xlsx_arrow
    import xlsxopc.package_catalog as package_catalog

    def reject_whole_source_read(source):
        raise AssertionError("file-backed OPC readers must not materialize the whole XLSX")

    monkeypatch.setattr(package_catalog, "_read_source", reject_whole_source_read, raising=False)

    source_bytes, opaque_payload = _minimal_xlsx()
    source_file = tmp_path / "input.xlsx"
    source_file.write_bytes(source_bytes)

    with read_xlsx_arrow(
        source_file,
        storage="parquet",
        source_storage="file",
        batch_size=2,
        staging_directory=tmp_path,
    ) as catalog:
        assert catalog.source.raw_blob is None
        assert catalog.source.source_path is not None
        snapshot = Path(catalog.source.source_path)
        assert snapshot.is_file()
        assert catalog.source.byte_size == len(source_bytes)
        assert catalog.source.sha256
        assert catalog.source.read_bytes() == source_bytes
        assert b"".join(catalog.source.iter_chunks(7)) == source_bytes
        assert catalog.tables["cells"].row_count == 1
        assert catalog.read_part_bytes("xl/embeddings/object.bin") == opaque_payload

    assert not snapshot.exists()


def test_sqlite_arrow_sink_streams_file_backed_source_blob_when_available(tmp_path):
    import sqlite3

    from xlsxcontract import SourceRecord
    from xlsxflow import TargetContract
    from examples.sqlite_arrow_sink import SQLiteArrowSink

    source_bytes, _ = _minimal_xlsx()
    source_file = tmp_path / "snapshot.xlsx"
    source_file.write_bytes(source_bytes)
    source = SourceRecord(
        source_id="file-source",
        file_name="snapshot.xlsx",
        byte_size=len(source_bytes),
        sha256=__import__("hashlib").sha256(source_bytes).hexdigest(),
        raw_blob=None,
        source_path=str(source_file),
    )
    target = TargetContract.from_dict({
        "contract_version": "1",
        "relations": [{
            "name": "file_source_rows",
            "columns": [{"name": "id", "type": "int64", "nullable": False}],
        }],
    })

    with sqlite3.connect(":memory:") as connection:
        sink = SQLiteArrowSink(connection)
        sink.begin(source, target)
        sink.commit()
        stored = connection.execute(
            "SELECT raw_blob FROM _xlsxflow_sources WHERE source_id = ?",
            ("file-source",),
        ).fetchone()[0]
        assert stored == source_bytes


def test_sqlite_database_sink_maps_graph_entities_and_enforces_edge_cardinality():
    import sqlite3
    import pytest

    pa = pytest.importorskip("pyarrow")
    from xlsxcontract import SourceRecord
    from xlsxflow import DatabaseContract
    from examples.sqlite_arrow_sink import SQLiteDatabaseSink

    contract = DatabaseContract.from_dict({
        "contract_version": "1",
        "model_kind": "graph",
        "entities": [{
            "name": "Person",
            "fields": [
                {"name": "id", "type": "int64", "nullable": False},
                {"name": "name", "type": "utf8", "nullable": False},
            ],
            "primary_key": ["id"],
        }],
        "relationships": [{
            "name": "follows",
            "source_entity": "Person",
            "target_entity": "Person",
            "source_key": ["id"],
            "target_key": ["id"],
            "cardinality": "one_to_many",
            "direction": "directed",
        }],
    })
    source = SourceRecord(
        source_id="sqlite-graph",
        file_name="graph.xlsx",
        byte_size=1,
        sha256="0" * 64,
        raw_blob=b"x",
    )
    people = pa.table({
        "id": pa.array([1, 2, 3], type=pa.int64()),
        "name": ["Ada", "Bob", "Cleo"],
    }).to_batches()[0]
    valid_edges = pa.table({
        "source_id": pa.array([1], type=pa.int64()),
        "target_id": pa.array([2], type=pa.int64()),
    }).to_batches()[0]
    duplicate_target_edges = pa.table({
        "source_id": pa.array([1, 3], type=pa.int64()),
        "target_id": pa.array([2, 2], type=pa.int64()),
    }).to_batches()[0]

    with sqlite3.connect(":memory:") as connection:
        sink = SQLiteDatabaseSink(connection)
        sink.begin(source, contract)
        sink.write_batch("Person", people)
        sink.write_batch("follows", valid_edges)
        sink.commit()
        assert connection.execute("SELECT COUNT(*) FROM Person").fetchone()[0] == 3
        assert connection.execute("SELECT COUNT(*) FROM follows").fetchone()[0] == 1

        sink.begin(source, contract)
        with pytest.raises(sqlite3.IntegrityError):
            sink.write_batch("follows", duplicate_target_edges)
        sink.rollback()
        assert connection.execute("SELECT COUNT(*) FROM follows").fetchone()[0] == 1


def test_sqlite_arrow_sink_rejects_existing_table_with_wrong_primary_key():
    import sqlite3
    import pytest

    from xlsxcontract import SourceRecord
    from xlsxflow import TargetContract
    from examples.sqlite_arrow_sink import SQLiteArrowSink

    target = TargetContract.from_dict({
        "contract_version": "1",
        "relations": [{
            "name": "items",
            "columns": [
                {"name": "id", "type": "int64", "nullable": False},
                {"name": "name", "type": "utf8", "nullable": False},
            ],
            "primary_key": ["id"],
        }],
    })
    source = SourceRecord("pk-check", "source.xlsx", 1, "0" * 64, b"x")
    with sqlite3.connect(":memory:") as connection:
        connection.execute(
            "CREATE TABLE items (id INTEGER NOT NULL, name TEXT NOT NULL)"
        )
        sink = SQLiteArrowSink(connection)
        with pytest.raises(ValueError, match="primary key"):
            sink.begin(source, target)
        assert not connection.in_transaction


def test_sqlite_database_sink_rejects_stale_unique_index_with_wrong_columns():
    import sqlite3
    import pytest

    from xlsxcontract import SourceRecord
    from xlsxflow import DatabaseContract
    from examples.sqlite_arrow_sink import SQLiteDatabaseSink

    contract = DatabaseContract.from_dict({
        "contract_version": "1",
        "model_kind": "graph",
        "entities": [{
            "name": "Person",
            "fields": [{"name": "id", "type": "int64", "nullable": False}],
            "primary_key": ["id"],
        }],
        "relationships": [{
            "name": "follows",
            "source_entity": "Person",
            "target_entity": "Person",
            "source_key": ["id"],
            "target_key": ["id"],
            "cardinality": "one_to_many",
        }],
    })
    source = SourceRecord("index-check", "source.xlsx", 1, "0" * 64, b"x")
    with sqlite3.connect(":memory:") as connection:
        connection.execute("CREATE TABLE Person (id INTEGER NOT NULL PRIMARY KEY)")
        connection.execute(
            "CREATE TABLE follows (source_id INTEGER NOT NULL, target_id INTEGER NOT NULL)"
        )
        connection.execute(
            "CREATE UNIQUE INDEX _xlsxflow_uq_follows_target_cardinality "
            "ON follows (source_id)"
        )
        sink = SQLiteDatabaseSink(connection)
        with pytest.raises(ValueError, match="index.*columns"):
            sink.begin(source, contract)
        assert not connection.in_transaction


def test_recursive_target_types_validate_against_arrow_schema():
    pytest.importorskip("pyarrow")
    import pyarrow as pa

    from xlsxflow import TargetContract

    target = TargetContract.from_dict({
        "contract_version": "1",
        "relations": [{
            "name": "documents",
            "columns": [
                {"name": "id", "type": "int64", "nullable": False},
                {
                    "name": "payload",
                    "type": {
                        "kind": "struct",
                        "fields": [
                            {"name": "city", "type": "utf8", "nullable": False},
                            {"name": "scores", "type": {"kind": "list", "element_type": "int32"}},
                            {
                                "name": "metadata",
                                "type": {
                                    "kind": "map",
                                    "key_type": "utf8",
                                    "value_type": {"kind": "decimal", "precision": 10, "scale": 2},
                                },
                            },
                        ],
                    },
                },
            ],
        }],
    })
    payload_type = pa.struct([
        pa.field("city", pa.string(), nullable=False),
        pa.field("scores", pa.list_(pa.int32())),
        pa.field("metadata", pa.map_(pa.string(), pa.decimal128(10, 2))),
    ])
    target.validate_schema(
        "documents",
        pa.schema([
            pa.field("id", pa.int64(), nullable=False),
            pa.field("payload", payload_type),
        ]),
    )
    with pytest.raises(TypeError, match="Arrow type mismatch"):
        target.validate_schema(
            "documents",
            pa.schema([
                pa.field("id", pa.int64(), nullable=False),
                pa.field("payload", pa.struct([pa.field("city", pa.int64())])),
            ]),
        )


def test_database_contract_preserves_nested_document_types():
    from xlsxflow import DataTypeSpec, DatabaseContract

    contract = DatabaseContract.from_dict({
        "contract_version": "1",
        "model_kind": "document",
        "entities": [{
            "name": "Document",
            "fields": [
                {"name": "id", "type": "int64", "nullable": False},
                {
                    "name": "body",
                    "type": {
                        "kind": "struct",
                        "fields": [
                            {"name": "title", "type": "utf8", "nullable": False},
                            {"name": "tags", "type": {"kind": "list", "element_type": "utf8"}},
                        ],
                    },
                },
            ],
            "primary_key": ["id"],
        }],
    })
    target = contract.to_target_contract()
    body_type = target.relation("Document").columns[1].logical_type
    assert isinstance(body_type, DataTypeSpec)
    assert body_type.kind == "struct"
    assert body_type.fields[1].logical_type.kind == "list"


def test_recursive_database_types_are_validated_by_cue():
    if shutil.which("cue") is None:
        pytest.skip("CUE CLI is not installed")
    from xlsxflow import validate_with_cue

    database = {
        "contract_version": "1",
        "model_kind": "document",
        "entities": [{
            "name": "Document",
            "fields": [
                {"name": "id", "type": "int64", "nullable": False},
                {
                    "name": "body",
                    "type": {
                        "kind": "struct",
                        "fields": [
                            {"name": "title", "type": "utf8"},
                            {
                                "name": "values",
                                "type": {
                                    "kind": "list",
                                    "element_type": {
                                        "kind": "decimal", "precision": 8, "scale": 2,
                                    },
                                },
                            },
                        ],
                    },
                },
            ],
            "primary_key": ["id"],
        }],
    }
    target = {
        "contract_version": "1",
        "relations": [{
            "name": "documents",
            "columns": [{
                "name": "payload",
                "type": {
                    "kind": "struct",
                    "fields": [{"name": "title", "type": "utf8"}],
                },
            }],
        }],
    }
    validate_with_cue(database, "database", "#DatabaseContract")
    validate_with_cue(target, "target", "#TargetContract")


def test_recursive_type_parser_rejects_invalid_decimal_scale():
    from xlsxflow import TargetContract

    with pytest.raises(ValueError, match="decimal precision/scale is invalid"):
        TargetContract.from_dict({
            "contract_version": "1",
            "relations": [{
                "name": "bad_decimal",
                "columns": [{
                    "name": "amount",
                    "type": {"kind": "decimal", "precision": 4, "scale": 5},
                }],
            }],
        })


def test_sqlite_reference_sink_rejects_nested_arrow_types_explicitly():
    import sqlite3

    from xlsxcontract import SourceRecord
    from xlsxflow import TargetContract
    from examples.sqlite_arrow_sink import SQLiteArrowSink

    target = TargetContract.from_dict({
        "contract_version": "1",
        "relations": [{
            "name": "documents",
            "columns": [{
                "name": "payload",
                "type": {
                    "kind": "struct",
                    "fields": [{"name": "title", "type": "utf8"}],
                },
            }],
        }],
    })
    source = SourceRecord("nested-sqlite", "source.xlsx", 1, "0" * 64, b"x")
    with sqlite3.connect(":memory:") as connection:
        sink = SQLiteArrowSink(connection)
        with pytest.raises(TypeError, match="does not support nested/parameterized"):
            sink.begin(source, target)
        assert not connection.in_transaction


def test_nested_struct_nullability_is_checked_in_schema_and_batches():
    pytest.importorskip("pyarrow")
    import pyarrow as pa

    from xlsxflow import TargetContract

    target = TargetContract.from_dict({
        "contract_version": "1",
        "relations": [{
            "name": "documents",
            "columns": [{
                "name": "payload",
                "type": {
                    "kind": "struct",
                    "fields": [{"name": "city", "type": "utf8", "nullable": False}],
                },
            }],
        }],
    })

    nullable_city = pa.struct([pa.field("city", pa.string(), nullable=True)])
    with pytest.raises(TypeError, match="Arrow type mismatch"):
        target.validate_schema(
            "documents",
            pa.schema([pa.field("payload", nullable_city)]),
        )

    nonnullable_city = pa.field("city", pa.string(), nullable=False)
    schema = pa.schema([pa.field("payload", pa.struct([nonnullable_city]))])
    target.validate_schema("documents", schema)

    invalid_struct = pa.StructArray.from_arrays(
        [pa.array(["Haifa", None], type=pa.string())],
        fields=[nonnullable_city],
    )
    invalid_batch = pa.RecordBatch.from_arrays([invalid_struct], names=["payload"])
    with pytest.raises(ValueError, match="non-nullable nested field documents.payload.city"):
        target.validate_batch("documents", invalid_batch)

    parent_null_struct = pa.StructArray.from_arrays(
        [pa.array(["Haifa", None], type=pa.string())],
        fields=[nonnullable_city],
        mask=pa.array([False, True]),
    )
    parent_null_batch = pa.RecordBatch.from_arrays([parent_null_struct], names=["payload"])
    target.validate_batch("documents", parent_null_batch)


def test_large_xlsx_benchmark_generator_creates_readable_standard_package(tmp_path):
    pytest.importorskip("pyarrow")

    from benchmarks.benchmark_large_xlsx import write_synthetic_xlsx
    from xlsxflow import read_xlsx_arrow

    workbook = tmp_path / "synthetic.xlsx"
    write_synthetic_xlsx(workbook, rows=5)
    with read_xlsx_arrow(
        workbook, storage="parquet", source_storage="file", batch_size=4
    ) as catalog:
        assert catalog.report.complete
        assert catalog.report.cell_count == 10
        assert catalog.tables["cells"].row_count == 10


def test_mapping_plan_accepts_decimal_cast_and_rejects_nested_casts():
    from xlsxflow import MappingPlan

    valid = MappingPlan.from_dict({
        "mapping_version": "1",
        "relations": [{
            "source_relation": "cells",
            "target_relation": "amounts",
            "projections": [{
                "target_column": "amount",
                "source_column": "value_text",
                "cast_to": {"kind": "decimal", "precision": 12, "scale": 3},
            }],
        }],
    })
    assert valid.relations[0].projections[0].cast_to.kind == "decimal"

    with pytest.raises(ValueError, match="cast_to supports scalar and decimal"):
        MappingPlan.from_dict({
            "mapping_version": "1",
            "relations": [{
                "source_relation": "cells",
                "target_relation": "amounts",
                "projections": [{
                    "target_column": "amount",
                    "source_column": "value_text",
                    "cast_to": {"kind": "list", "element_type": "utf8"},
                }],
            }],
        })


def test_datafusion_decimal_cast_streams_decimal128_batches():
    pytest.importorskip("datafusion")
    import pyarrow as pa
    from decimal import Decimal

    from xlsxcontract import InventoryReport, SourceRecord
    from xlsxflow import (
        ArrowCatalog,
        DataFusionEngine,
        MappingPlan,
        TargetContract,
        write_datafusion_results,
    )

    source = SourceRecord(
        source_id="decimal-source",
        file_name="amounts.xlsx",
        byte_size=1,
        sha256="0" * 64,
        raw_blob=b"x",
    )
    report = InventoryReport(
        source_id="decimal-source", file_name="amounts.xlsx", source_size_bytes=1,
        source_sha256="0" * 64, package_part_count=0, sheet_count=0,
        relationship_count=0, cell_count=2, structure_count=0,
        embedded_object_count=0, control_count=0,
        records_written=0, diagnostic_count=0, complete=True, incomplete_reasons=(),
    )
    catalog = ArrowCatalog(
        source=source,
        tables={"cells": pa.table({
            "value_text": ["17.25", "23.00"],
        })},
        report=report,
    )
    target = TargetContract.from_dict({
        "contract_version": "1",
        "relations": [{
            "name": "amounts",
            "columns": [{
                "name": "amount",
                "type": {"kind": "decimal", "precision": 10, "scale": 2},
                "nullable": False,
            }],
        }],
    })
    mapping = MappingPlan.from_dict({
        "mapping_version": "1",
        "relations": [{
            "source_relation": "cells",
            "target_relation": "amounts",
            "projections": [{
                "target_column": "amount",
                "source_column": "value_text",
                "cast_to": {"kind": "decimal", "precision": 10, "scale": 2},
            }],
        }],
    })

    class Sink:
        def __init__(self):
            self.rows = []
            self.committed = False
            self.rolled_back = False

        def begin(self, received_source, received_target):
            assert received_source.source_id == "decimal-source"

        def write_batch(self, relation, batch):
            self.rows.extend(batch.to_pylist())

        def commit(self):
            self.committed = True

        def rollback(self):
            self.rolled_back = True

    sink = Sink()
    result = write_datafusion_results(
        catalog, target, mapping, sink, engine=DataFusionEngine()
    )
    assert sink.committed and not sink.rolled_back
    assert result.row_counts["amounts"] == 2
    assert sink.rows == [
        {"amount": Decimal("17.25")},
        {"amount": Decimal("23.00")},
    ]


def test_cue_mapping_schema_accepts_decimal_cast():
    if shutil.which("cue") is None:
        pytest.skip("CUE CLI is not installed")
    from xlsxflow import validate_with_cue

    mapping = {
        "mapping_version": "1",
        "lossy_conversion_policy": "reject",
        "relations": [{
            "source_relation": "cells",
            "target_relation": "amounts",
            "projections": [{
                "target_column": "amount",
                "source_column": "value_text",
                "cast_to": {"kind": "decimal", "precision": 12, "scale": 3},
            }],
        }],
    }
    validate_with_cue(mapping, "mapping", "#MappingPlan")


def _sqlite_referential_integrity_contract():
    from xlsxflow import DatabaseContract

    return DatabaseContract.from_dict({
        "contract_version": "1",
        "model_kind": "graph",
        "entities": [
            {
                "name": "Person",
                "fields": [{"name": "id", "type": "int64", "nullable": False}],
                "primary_key": ["id"],
            },
            {
                "name": "Team",
                "fields": [{"name": "id", "type": "int64", "nullable": False}],
                "primary_key": ["id"],
            },
        ],
        "relationships": [{
            "name": "membership",
            "source_entity": "Person",
            "target_entity": "Team",
            "source_key": ["id"],
            "target_key": ["id"],
            "cardinality": "many_to_many",
        }],
    })


def test_sqlite_database_sink_rejects_missing_relationship_endpoints():
    pytest.importorskip("pyarrow")
    import sqlite3

    import pyarrow as pa
    from xlsxcontract import SourceRecord
    from examples.sqlite_arrow_sink import SQLiteDatabaseSink

    source = SourceRecord("missing-endpoint", "source.xlsx", 1, "0" * 64, b"x")
    person_batch = pa.record_batch([pa.array([1], type=pa.int64())], names=["id"])
    team_batch = pa.record_batch([pa.array([2], type=pa.int64())], names=["id"])

    with sqlite3.connect(":memory:") as connection:
        sink = SQLiteDatabaseSink(connection)
        sink.begin(source, _sqlite_referential_integrity_contract())
        sink.write_batch("Person", person_batch)
        sink.write_batch("Team", team_batch)

        missing_person = pa.record_batch(
            [
                pa.array([999], type=pa.int64()),
                pa.array([2], type=pa.int64()),
            ],
            names=["source_id", "target_id"],
        )
        with pytest.raises(sqlite3.IntegrityError, match="relationship endpoint does not exist"):
            sink.write_batch("membership", missing_person)

        missing_team = pa.record_batch(
            [
                pa.array([1], type=pa.int64()),
                pa.array([999], type=pa.int64()),
            ],
            names=["source_id", "target_id"],
        )
        with pytest.raises(sqlite3.IntegrityError, match="relationship endpoint does not exist"):
            sink.write_batch("membership", missing_team)

        sink.rollback()
        assert connection.execute(
            "SELECT 1 FROM sqlite_master WHERE type = 'table' AND name = 'membership'"
        ).fetchone() is None


def test_sqlite_database_sink_prevents_delete_or_update_of_referenced_keys():
    pytest.importorskip("pyarrow")
    import sqlite3

    import pyarrow as pa
    from xlsxcontract import SourceRecord
    from examples.sqlite_arrow_sink import SQLiteDatabaseSink

    source = SourceRecord("referenced-key", "source.xlsx", 1, "0" * 64, b"x")
    person_batch = pa.record_batch([pa.array([1], type=pa.int64())], names=["id"])
    team_batch = pa.record_batch([pa.array([2], type=pa.int64())], names=["id"])
    membership_batch = pa.record_batch(
        [
            pa.array([1], type=pa.int64()),
            pa.array([2], type=pa.int64()),
        ],
        names=["source_id", "target_id"],
    )

    with sqlite3.connect(":memory:") as connection:
        sink = SQLiteDatabaseSink(connection)
        sink.begin(source, _sqlite_referential_integrity_contract())
        sink.write_batch("Person", person_batch)
        sink.write_batch("Team", team_batch)
        sink.write_batch("membership", membership_batch)
        sink.commit()

        with pytest.raises(sqlite3.IntegrityError, match="entity key is referenced"):
            connection.execute('DELETE FROM "Person" WHERE "id" = 1')
        with pytest.raises(sqlite3.IntegrityError, match="entity key is referenced"):
            connection.execute('UPDATE "Team" SET "id" = 3 WHERE "id" = 2')

        assert connection.execute('SELECT "id" FROM "Person"').fetchall() == [(1,)]
        assert connection.execute('SELECT "id" FROM "Team"').fetchall() == [(2,)]
        assert connection.execute('SELECT "source_id", "target_id" FROM "membership"').fetchall() == [(1, 2)]


def test_sqlite_database_sink_rejects_updates_to_relationship_endpoints():
    pytest.importorskip("pyarrow")
    import sqlite3

    import pyarrow as pa
    from xlsxcontract import SourceRecord
    from examples.sqlite_arrow_sink import SQLiteDatabaseSink

    source = SourceRecord("updated-edge", "source.xlsx", 1, "0" * 64, b"x")
    with sqlite3.connect(":memory:") as connection:
        sink = SQLiteDatabaseSink(connection)
        sink.begin(source, _sqlite_referential_integrity_contract())
        sink.write_batch(
            "Person",
            pa.record_batch([pa.array([1], type=pa.int64())], names=["id"]),
        )
        sink.write_batch(
            "Team",
            pa.record_batch([pa.array([2], type=pa.int64())], names=["id"]),
        )
        sink.write_batch(
            "membership",
            pa.record_batch(
                [
                    pa.array([1], type=pa.int64()),
                    pa.array([2], type=pa.int64()),
                ],
                names=["source_id", "target_id"],
            ),
        )
        sink.commit()

        with pytest.raises(sqlite3.IntegrityError, match="relationship endpoint does not exist"):
            connection.execute(
                'UPDATE "membership" SET "target_id" = 999 WHERE "source_id" = 1'
            )
        assert connection.execute('SELECT "target_id" FROM "membership"').fetchall() == [(2,)]


def test_target_contract_rejects_duplicate_primary_key_columns():
    from xlsxflow import TargetContract

    with pytest.raises(ValueError, match="duplicate primary_key column"):
        TargetContract.from_dict({
            "contract_version": "1",
            "relations": [{
                "name": "items",
                "columns": [{"name": "id", "type": "int64", "nullable": False}],
                "primary_key": ["id", "id"],
            }],
        })



def test_list_element_nullability_is_checked_against_arrow_schema():
    pytest.importorskip("pyarrow")
    import pyarrow as pa

    from xlsxflow import TargetContract

    target = TargetContract.from_dict({
        "contract_version": "1",
        "relations": [{
            "name": "items",
            "columns": [{
                "name": "values",
                "type": {
                    "kind": "list",
                    "element_type": "int64",
                    "element_nullable": False,
                },
            }],
        }],
    })
    nonnullable_list = pa.list_(pa.field("item", pa.int64(), nullable=False))
    target.validate_schema("items", pa.schema([pa.field("values", nonnullable_list)]))

    nullable_list = pa.list_(pa.field("item", pa.int64(), nullable=True))
    with pytest.raises(TypeError, match="Arrow type mismatch"):
        target.validate_schema("items", pa.schema([pa.field("values", nullable_list)]))


def test_null_parent_list_ignores_hidden_nested_child_values():
    pytest.importorskip("pyarrow")
    import pyarrow as pa

    from xlsxflow import TargetContract

    target = TargetContract.from_dict({
        "contract_version": "1",
        "relations": [{
            "name": "items",
            "columns": [{
                "name": "values",
                "type": {
                    "kind": "list",
                    "element_type": {
                        "kind": "struct",
                        "fields": [{"name": "city", "type": "utf8", "nullable": False}],
                    },
                },
            }],
        }],
    })
    city_field = pa.field("city", pa.string(), nullable=False)
    struct_type = pa.struct([city_field])
    list_type = pa.list_(pa.field("item", struct_type, nullable=True))
    values = pa.StructArray.from_arrays(
        [pa.array([None, "Haifa"], type=pa.string())],
        fields=[city_field],
    )
    lists = pa.ListArray.from_arrays(
        pa.array([0, 1, 2], type=pa.int32()),
        values,
        type=list_type,
        mask=pa.array([True, False]),
    )
    batch = pa.RecordBatch.from_arrays([lists], names=["values"])
    target.validate_schema("items", batch.schema)
    target.validate_batch("items", batch)

    visible_bad_child = pa.StructArray.from_arrays(
        [pa.array([None], type=pa.string())],
        fields=[city_field],
    )
    invalid_lists = pa.ListArray.from_arrays(
        pa.array([0, 1], type=pa.int32()),
        visible_bad_child,
        type=list_type,
    )
    invalid_batch = pa.RecordBatch.from_arrays([invalid_lists], names=["values"])
    with pytest.raises(ValueError, match="non-nullable nested field items.values\\[\\].city"):
        target.validate_batch("items", invalid_batch)


def test_map_value_nullability_is_checked_against_arrow_schema():
    pytest.importorskip("pyarrow")
    import pyarrow as pa

    from xlsxflow import TargetContract

    target = TargetContract.from_dict({
        "contract_version": "1",
        "relations": [{
            "name": "documents",
            "columns": [{
                "name": "metadata",
                "type": {
                    "kind": "map",
                    "key_type": "utf8",
                    "value_type": "int64",
                    "value_nullable": False,
                },
            }],
        }],
    })
    nonnullable_map = pa.map_(pa.string(), pa.field("value", pa.int64(), nullable=False))
    target.validate_schema("documents", pa.schema([pa.field("metadata", nonnullable_map)]))

    nullable_map = pa.map_(pa.string(), pa.field("value", pa.int64(), nullable=True))
    with pytest.raises(TypeError, match="Arrow type mismatch"):
        target.validate_schema("documents", pa.schema([pa.field("metadata", nullable_map)]))

def test_recursive_list_and_map_nullability_cue_schema_round_trip():
    if shutil.which("cue") is None:
        pytest.skip("CUE CLI is not installed")
    from xlsxflow import DatabaseContract, validate_with_cue

    database = {
        "contract_version": "1",
        "model_kind": "document",
        "entities": [{
            "name": "Document",
            "fields": [
                {"name": "id", "type": "int64", "nullable": False},
                {
                    "name": "tags",
                    "type": {
                        "kind": "list",
                        "element_type": "utf8",
                        "element_nullable": False,
                    },
                },
                {
                    "name": "metadata",
                    "type": {
                        "kind": "map",
                        "key_type": "utf8",
                        "value_type": "int64",
                        "value_nullable": False,
                    },
                },
            ],
            "primary_key": ["id"],
        }],
    }
    validate_with_cue(database, "database", "#DatabaseContract")
    target = DatabaseContract.from_dict(database).to_target_contract()
    tags_type = target.relation("Document").columns[1].logical_type
    metadata_type = target.relation("Document").columns[2].logical_type
    assert tags_type.element_nullable is False
    assert metadata_type.value_nullable is False
    validate_with_cue(
        {
            "contract_version": "1",
            "relations": [{
                "name": "Document",
                "columns": [
                    {"name": "tags", "type": {
                        "kind": "list", "element_type": "utf8", "element_nullable": False
                    }},
                    {"name": "metadata", "type": {
                        "kind": "map", "key_type": "utf8", "value_type": "int64",
                        "value_nullable": False
                    }},
                ],
            }],
        },
        "target",
        "#TargetContract",
    )



def test_null_parent_map_ignores_hidden_nested_child_values():
    pytest.importorskip("pyarrow")
    import pyarrow as pa

    from xlsxflow import TargetContract

    target = TargetContract.from_dict({
        "contract_version": "1",
        "relations": [{
            "name": "documents",
            "columns": [{
                "name": "metadata",
                "type": {
                    "kind": "map",
                    "key_type": "utf8",
                    "value_type": {
                        "kind": "struct",
                        "fields": [{"name": "city", "type": "utf8", "nullable": False}],
                    },
                },
            }],
        }],
    })
    city_field = pa.field("city", pa.string(), nullable=False)
    struct_type = pa.struct([city_field])
    map_type = pa.map_(pa.string(), pa.field("value", struct_type, nullable=True))
    values = pa.StructArray.from_arrays(
        [pa.array([None, "Haifa"], type=pa.string())],
        fields=[city_field],
    )
    maps = pa.MapArray.from_arrays(
        pa.array([0, 1, 2], type=pa.int32()),
        pa.array(["hidden", "visible"], type=pa.string()),
        values,
        type=map_type,
        mask=pa.array([True, False]),
    )
    batch = pa.RecordBatch.from_arrays([maps], names=["metadata"])
    target.validate_schema("documents", batch.schema)
    target.validate_batch("documents", batch)

    visible_bad_value = pa.StructArray.from_arrays(
        [pa.array([None], type=pa.string())],
        fields=[city_field],
    )
    invalid_map = pa.MapArray.from_arrays(
        pa.array([0, 1], type=pa.int32()),
        pa.array(["visible"], type=pa.string()),
        visible_bad_value,
        type=map_type,
    )
    invalid_batch = pa.RecordBatch.from_arrays([invalid_map], names=["metadata"])
    with pytest.raises(ValueError, match="non-nullable nested field documents.metadata\\{value\\}.city"):
        target.validate_batch("documents", invalid_batch)



def test_sliced_list_nested_nullability_uses_absolute_child_offsets():
    pytest.importorskip("pyarrow")
    import pyarrow as pa

    from xlsxflow import TargetContract

    target = TargetContract.from_dict({
        "contract_version": "1",
        "relations": [{
            "name": "items",
            "columns": [{
                "name": "values",
                "type": {
                    "kind": "list",
                    "element_type": {
                        "kind": "struct",
                        "fields": [{"name": "city", "type": "utf8", "nullable": False}],
                    },
                },
            }],
        }],
    })
    city_field = pa.field("city", pa.string(), nullable=False)
    item_type = pa.struct([city_field])
    list_type = pa.list_(pa.field("item", item_type, nullable=True))
    items = pa.StructArray.from_arrays(
        [pa.array([None, "Haifa", None], type=pa.string())],
        fields=[city_field],
    )
    lists = pa.ListArray.from_arrays(
        pa.array([0, 1, 2, 3], type=pa.int32()),
        items,
        type=list_type,
    )

    sliced_batch = pa.RecordBatch.from_arrays(
        [lists.slice(1, 1)], names=["values"]
    )
    target.validate_schema("items", sliced_batch.schema)
    target.validate_batch("items", sliced_batch)

    full_batch = pa.RecordBatch.from_arrays([lists], names=["values"])
    with pytest.raises(ValueError, match="non-nullable nested field items.values\\[\\].city"):
        target.validate_batch("items", full_batch)


def test_sliced_map_nested_nullability_uses_absolute_child_offsets():
    pytest.importorskip("pyarrow")
    import pyarrow as pa

    from xlsxflow import TargetContract

    target = TargetContract.from_dict({
        "contract_version": "1",
        "relations": [{
            "name": "documents",
            "columns": [{
                "name": "metadata",
                "type": {
                    "kind": "map",
                    "key_type": "utf8",
                    "value_type": {
                        "kind": "struct",
                        "fields": [{"name": "city", "type": "utf8", "nullable": False}],
                    },
                },
            }],
        }],
    })
    city_field = pa.field("city", pa.string(), nullable=False)
    value_type = pa.struct([city_field])
    map_type = pa.map_(pa.string(), pa.field("value", value_type, nullable=True))
    values = pa.StructArray.from_arrays(
        [pa.array([None, "Haifa", None], type=pa.string())],
        fields=[city_field],
    )
    maps = pa.MapArray.from_arrays(
        pa.array([0, 1, 2, 3], type=pa.int32()),
        pa.array(["first", "second", "third"], type=pa.string()),
        values,
        type=map_type,
    )

    sliced_batch = pa.RecordBatch.from_arrays(
        [maps.slice(1, 1)], names=["metadata"]
    )
    target.validate_schema("documents", sliced_batch.schema)
    target.validate_batch("documents", sliced_batch)

    full_batch = pa.RecordBatch.from_arrays([maps], names=["metadata"])
    with pytest.raises(ValueError, match="non-nullable nested field documents.metadata\\{value\\}.city"):
        target.validate_batch("documents", full_batch)


def test_file_backed_inventory_uses_unique_snapshot_and_never_overwrites_input(tmp_path):
    from pathlib import Path

    from xlsxcontract import InventoryOptions, write_xlsx_inventory

    source_bytes, _ = _minimal_xlsx()
    # This deliberately collides with the old fixed snapshot filename.
    original_path = tmp_path / "source_snapshot.xlsx"
    original_path.write_bytes(source_bytes)

    class CapturingSink:
        def __init__(self):
            self.source = None
            self.begun = False
            self.committed = False

        def begin(self, source):
            self.source = source
            self.begun = True

        def write(self, record):
            pass

        def commit(self):
            self.committed = True

        def rollback(self):
            self.begun = False

    first_sink = CapturingSink()
    write_xlsx_inventory(
        original_path,
        first_sink,
        options=InventoryOptions(include_package_part_blobs=False),
        source_storage="file",
        source_directory=tmp_path,
    )
    assert first_sink.begun and first_sink.committed
    assert original_path.read_bytes() == source_bytes
    first_snapshot = Path(first_sink.source.source_path)
    assert first_snapshot != original_path
    assert first_snapshot.is_file()
    assert first_snapshot.read_bytes() == source_bytes

    second_sink = CapturingSink()
    write_xlsx_inventory(
        original_path,
        second_sink,
        options=InventoryOptions(include_package_part_blobs=False),
        source_storage="file",
        source_directory=tmp_path,
    )
    second_snapshot = Path(second_sink.source.source_path)
    assert second_snapshot != first_snapshot
    assert second_snapshot.is_file()
    assert second_snapshot.read_bytes() == source_bytes
    assert original_path.read_bytes() == source_bytes


def _nested_window_plan():
    return {
        "plan_version": "1",
        "nodes": [
            {"id": "source", "op": "scan", "relation": "items"},
            {
                "id": "expanded",
                "op": "explode",
                "input": "source",
                "column": "tags",
                "output_column": "tag",
            },
            {
                "id": "windowed",
                "op": "window",
                "input": "expanded",
                "partition_by": ["group_id"],
                "order_by": [{"column": "amount", "direction": "desc"}],
                "columns": [
                    {"name": "row_number", "function": "row_number"},
                    {"name": "rank_value", "function": "rank"},
                    {"name": "group_total", "function": "sum", "column": "amount"},
                ],
            },
            {
                "id": "projected",
                "op": "project",
                "input": "windowed",
                "columns": [
                    {"name": "id", "expr": {"column": "id"}},
                    {"name": "group_id", "expr": {"column": "group_id"}},
                    {"name": "amount", "expr": {"column": "amount"}},
                    {"name": "tag", "expr": {"column": "tag"}},
                    {"name": "row_number", "expr": {"column": "row_number"}},
                    {"name": "rank_value", "expr": {"column": "rank_value"}},
                    {"name": "group_total", "expr": {"column": "group_total"}},
                    {
                        "name": "amount_text",
                        "expr": {
                            "op": "cast",
                            "args": [{"column": "amount"}, {"literal": "utf8"}],
                        },
                    },
                    {
                        "name": "is_high",
                        "expr": {
                            "op": "if_else",
                            "args": [
                                {
                                    "op": "gt",
                                    "args": [{"column": "amount"}, {"literal": 8}],
                                },
                                {"literal": True},
                                {"literal": False},
                            ],
                        },
                    },
                ],
            },
        ],
        "outputs": [{"relation": "expanded_items", "node": "projected"}],
    }


def test_execution_plan_compiles_explode_window_and_safe_conditional_cast_expressions():
    tables = {
        "items": SimpleNamespace(
            column_names=["id", "group_id", "amount", "tags"]
        )
    }
    target = TargetContract.from_dict({
        "contract_version": "1",
        "relations": [{
            "name": "expanded_items",
            "columns": [
                {"name": "id", "type": "int64"},
                {"name": "group_id", "type": "utf8"},
                {"name": "amount", "type": "int64"},
                {"name": "tag", "type": "utf8"},
                {"name": "row_number", "type": "uint64"},
                {"name": "rank_value", "type": "uint64"},
                {"name": "group_total", "type": "int64"},
                {"name": "amount_text", "type": "utf8"},
                {"name": "is_high", "type": "bool"},
            ],
        }],
    })
    sql = compile_execution_plan_queries(tables, target, _nested_window_plan())["expanded_items"]
    assert 'UNNEST("input_rows"."tags") AS "tag"' in sql
    assert 'ROW_NUMBER() OVER (PARTITION BY "input_rows"."group_id" ORDER BY "input_rows"."amount" DESC)' in sql
    assert 'RANK() OVER ' in sql
    assert 'SUM("input_rows"."amount") OVER ' in sql
    assert 'CAST("amount" AS VARCHAR)' in sql
    assert 'CASE WHEN ("amount" > 8) THEN TRUE ELSE FALSE END' in sql


def test_explode_outer_and_window_validation_are_explicit():
    tables = {"items": SimpleNamespace(column_names=["id", "tags", "amount"])}
    target = TargetContract.from_dict({
        "contract_version": "1",
        "relations": [{
            "name": "out",
            "columns": [
                {"name": "id", "type": "int64"},
                {"name": "tag", "type": "utf8"},
            ],
        }],
    })
    outer_plan = {
        "plan_version": "1",
        "nodes": [
            {"id": "source", "op": "scan", "relation": "items"},
            {
                "id": "expanded",
                "op": "explode",
                "input": "source",
                "column": "tags",
                "output_column": "tag",
                "outer": True,
            },
            {
                "id": "projected",
                "op": "project",
                "input": "expanded",
                "columns": [
                    {"name": "id", "expr": {"column": "id"}},
                    {"name": "tag", "expr": {"column": "tag"}},
                ],
            },
        ],
        "outputs": [{"relation": "out", "node": "projected"}],
    }
    sql = compile_execution_plan_queries(tables, target, outer_plan)["out"]
    assert "UNNEST_OUTER(" in sql

    bad_window = {
        "plan_version": "1",
        "nodes": [
            {"id": "source", "op": "scan", "relation": "items"},
            {
                "id": "windowed",
                "op": "window",
                "input": "source",
                "columns": [{"name": "position", "function": "rank"}],
            },
        ],
        "outputs": [{"relation": "out", "node": "windowed"}],
    }
    bad_window_target = TargetContract.from_dict({
        "contract_version": "1",
        "relations": [{
            "name": "out",
            "columns": [
                {"name": "id", "type": "int64"},
                {"name": "tags", "type": {"kind": "list", "element_type": "utf8"}},
                {"name": "amount", "type": "int64"},
                {"name": "position", "type": "uint64"},
            ],
        }],
    })
    with pytest.raises(ValueError, match="require order_by"):
        compile_execution_plan_queries(tables, bad_window_target, bad_window)

    bad_cast = {
        "plan_version": "1",
        "nodes": [
            {"id": "source", "op": "scan", "relation": "items"},
            {
                "id": "projected",
                "op": "project",
                "input": "source",
                "columns": [{
                    "name": "id",
                    "expr": {
                        "op": "cast",
                        "args": [{"column": "id"}, {"literal": "arbitrary sql"}],
                    },
                }],
            },
        ],
        "outputs": [{"relation": "out", "node": "projected"}],
    }
    with pytest.raises(ValueError, match="unsupported cast target type"):
        compile_execution_plan_queries(
            tables,
            TargetContract.from_dict({
                "contract_version": "1",
                "relations": [{"name": "out", "columns": [{"name": "id", "type": "int64"}]}],
            }),
            bad_cast,
        )


def test_cue_cli_validates_explode_window_and_typed_expression_plan():
    if shutil.which("cue") is None:
        pytest.skip("CUE CLI is not installed")
    from xlsxflow import validate_with_cue

    validate_with_cue(_nested_window_plan(), "plan", "#ExecutionPlan")


def test_datafusion_executes_explode_window_and_typed_expressions():
    pytest.importorskip("datafusion")
    import pyarrow as pa

    from xlsxflow import DataFusionEngine

    source = pa.table({
        "id": pa.array([1, 2, 3], type=pa.int64()),
        "group_id": pa.array(["x", "x", "y"], type=pa.string()),
        "amount": pa.array([10, 20, 5], type=pa.int64()),
        "tags": pa.array([["a", "b"], [], ["c"]], type=pa.list_(pa.string())),
    })
    target = TargetContract.from_dict({
        "contract_version": "1",
        "relations": [{
            "name": "expanded_items",
            "columns": [
                {"name": "id", "type": "int64"},
                {"name": "group_id", "type": "utf8"},
                {"name": "amount", "type": "int64"},
                {"name": "tag", "type": "utf8"},
                {"name": "row_number", "type": "uint64"},
                {"name": "rank_value", "type": "uint64"},
                {"name": "group_total", "type": "int64"},
                {"name": "amount_text", "type": "utf8"},
                {"name": "is_high", "type": "bool"},
            ],
        }],
    })
    engine = DataFusionEngine()
    engine.register_tables({"items": source})
    query = compile_execution_plan_queries(
        {"items": source}, target, _nested_window_plan()
    )["expanded_items"]
    target.validate_schema("expanded_items", engine.schema(query))
    batches = list(engine.execute_batches(query))
    rows = [row for batch in batches for row in batch.to_pylist()]

    assert len(rows) == 3
    assert {row["tag"] for row in rows} == {"a", "b", "c"}
    assert all(row["rank_value"] == 1 for row in rows)
    assert {row["group_total"] for row in rows if row["group_id"] == "x"} == {20}
    assert {row["group_total"] for row in rows if row["group_id"] == "y"} == {5}
    assert {row["amount_text"] for row in rows} == {"10", "5"}
    assert {row["is_high"] for row in rows} == {True, False}
    for batch in batches:
        target.validate_batch("expanded_items", batch)
