from __future__ import annotations

from types import SimpleNamespace
import shutil

import pytest

from xlsxflow import MappingPlan, TargetContract, compile_mapping_queries, cue_schema_path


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
        def __init__(self):
            self.rows = []
            self.started = False
            self.committed = False
            self.rolled_back = False

        def begin(self, received_source, target):
            assert received_source.source_id == "source-1"
            self.started = True

        def write_batch(self, relation, batch):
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
    sink = Sink()
    result = write_datafusion_results(
        catalog, target, mapping, sink, engine=DataFusionEngine()
    )
    assert sink.started and sink.committed and not sink.rolled_back
    assert result.row_counts["sheet_cells"] == 2
    assert result.batch_counts["sheet_cells"] >= 1
    assert "relations" in result.substrait_plans["sheet_cells"]
    assert sorted(sink.rows, key=lambda row: row["cell_ref"]) == [
        {"sheet_name": "Data", "cell_ref": "A1", "value": "17"},
        {"sheet_name": "Data", "cell_ref": "A2", "value": "23"},
    ]
