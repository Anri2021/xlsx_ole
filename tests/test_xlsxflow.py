from __future__ import annotations

from io import BytesIO
from types import SimpleNamespace
import shutil
import zipfile

import pytest

from xlsxflow import MappingPlan, TargetContract, compile_mapping_queries, cue_schema_path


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


def test_arrow_path_rejects_cfb_inspection_even_without_engine_dependency():
    from xlsxcontract import InventoryOptions
    from xlsxflow import read_xlsx_arrow

    with pytest.raises(ValueError, match="limited to standard XLSX/OPC"):
        read_xlsx_arrow(b"not-read", options=InventoryOptions(inspect_cfb_parts=True))


def test_read_xlsx_arrow_builds_catalog_and_preserves_embedded_bytes_as_opaque_part():
    pytest.importorskip("pyarrow")
    from xlsxflow import read_xlsx_arrow

    source_bytes, opaque_payload = _minimal_xlsx()
    catalog = read_xlsx_arrow(source_bytes)

    assert catalog.source.raw_blob == source_bytes
    assert catalog.report.complete
    assert catalog.tables["cells"].num_rows == 1
    cell = catalog.tables["cells"].to_pylist()[0]
    assert cell["cell_reference"] == "A1"

    part_rows = catalog.tables["package_parts"].to_pylist()
    embedded_part = next(row for row in part_rows if row["part_name"] == "xl/embeddings/object.bin")
    assert embedded_part["raw_blob"] == opaque_payload

    objects = catalog.tables["embedded_objects"]
    assert objects.num_rows == 1
    assert "raw_blob" not in objects.column_names
    assert objects.to_pylist()[0]["target_part"] == "xl/embeddings/object.bin"


def test_cue_schema_resources_are_packaged():
    for name in ("catalog", "target", "mapping"):
        resource = cue_schema_path(name)
        assert resource.is_file()
    with pytest.raises(ValueError, match="unknown CUE schema"):
        cue_schema_path("unknown")


def test_cue_cli_validates_target_and_mapping_contracts():
    if shutil.which("cue") is None:
        pytest.skip("CUE CLI is not installed")
    from xlsxflow import validate_with_cue

    target = {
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
    }
    mapping = {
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
    }
    validate_with_cue(target, "target", "#TargetContract")
    validate_with_cue(mapping, "mapping", "#MappingPlan")
    invalid_target = {
        "contract_version": "1",
        "relations": [{
            "name": "sheet_cells",
            "columns": [{"name": "cell_ref", "type": "unknown"}],
        }],
    }
    with pytest.raises(ValueError, match="CUE validation failed"):
        validate_with_cue(invalid_target, "target", "#TargetContract")


def test_datafusion_exports_substrait_and_streams_to_transactional_sink():
    pytest.importorskip("datafusion")
    import pyarrow as pa

    from xlsxflow import ArrowCatalog, DataFusionEngine, write_datafusion_results
    from xlsxcontract import InventoryReport, SourceRecord

    source = SourceRecord(
        source_id="source-1",
        file_name="source.xlsx",
        byte_size=1,
        sha256="0" * 64,
        raw_blob=b"x",
    )
    report = InventoryReport(
        source_id="source-1", file_name="source.xlsx", source_size_bytes=1,
        source_sha256="0" * 64, package_part_count=0, sheet_count=0,
        relationship_count=0, cell_count=0, structure_count=0,
        embedded_object_count=0, control_count=0, cfb_container_count=0,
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

    class Sink:
        def __init__(self, fail=False):
            self.rows = []
            self.started = False
            self.committed = False
            self.rolled_back = False
            self.fail = fail

        def begin(self, received_source, target):
            assert received_source.source_id == "source-1"
            self.started = True

        def write_batch(self, relation, batch):
            if self.fail:
                raise RuntimeError("target write failed")
            self.rows.extend(batch.to_pylist())

        def commit(self):
            self.committed = True

        def rollback(self):
            self.rolled_back = True
            self.rows.clear()

    target = TargetContract.from_dict({
        "contract_version": "1",
        "relations": [{
            "name": "sheet_cells",
            "columns": [
                {"name": "sheet_name", "type": "utf8", "nullable": False},
                {"name": "cell_ref", "type": "utf8", "nullable": False},
                {"name": "value", "type": "utf8", "nullable": False},
            ],
        }],
    })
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
    engine = DataFusionEngine()
    sink = Sink()
    result = write_datafusion_results(catalog, target, mapping, sink, engine=engine)
    assert sink.started and sink.committed and not sink.rolled_back
    assert result.row_counts["sheet_cells"] == 2
    assert result.batch_counts["sheet_cells"] >= 1
    assert "relations" in result.substrait_plans["sheet_cells"]
    assert sorted(sink.rows, key=lambda row: row["cell_ref"]) == [
        {"sheet_name": "Data", "cell_ref": "A1", "value": "17"},
        {"sheet_name": "Data", "cell_ref": "A2", "value": "23"},
    ]

    failing_sink = Sink(fail=True)
    with pytest.raises(RuntimeError, match="target write failed"):
        write_datafusion_results(catalog, target, mapping, failing_sink, engine=engine)
    assert failing_sink.started
    assert failing_sink.rolled_back
    assert not failing_sink.committed


def test_sqlite_arrow_sink_persists_source_and_target_rows_transactionally():
    pytest.importorskip("datafusion")
    import sqlite3

    from xlsxflow import read_xlsx_arrow, write_datafusion_results
    from examples.sqlite_arrow_sink import SQLiteArrowSink

    source_bytes, opaque_payload = _minimal_xlsx()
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
        ],
        "outputs": [{"relation": "cell_values", "node": "duplicate_rows"}],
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
