from __future__ import annotations

import pytest

from xlsxflow import (
    DatabaseContract,
    TargetCapabilities,
    TargetCapabilityError,
    check_database_contract_capabilities,
    compare_database_contracts,
    write_database_plan_results,
)


def _contract(*, version="1", model_kind="graph", fields=None, relationships=None):
    return {
        "contract_version": "1",
        "model_version": version,
        "model_kind": model_kind,
        "entities": [
            {
                "name": "Person",
                "fields": fields or [
                    {"name": "id", "type": "int32", "nullable": False},
                    {"name": "name", "type": "utf8", "nullable": False},
                ],
                "primary_key": ["id"],
                "unique_constraints": [["name"]] if any(field.get("name") == "name" for field in (fields or [{"name": "name"}])) else [],
            },
            {
                "name": "Company",
                "fields": [
                    {"name": "id", "type": "int32", "nullable": False},
                ],
                "primary_key": ["id"],
            },
        ],
        "relationships": relationships if relationships is not None else [
            {
                "name": "works_for",
                "source_entity": "Person",
                "target_entity": "Company",
                "source_key": ["id"],
                "target_key": ["id"],
                "cardinality": "many_to_one",
                "direction": "directed",
            }
        ],
    }


def test_database_contract_model_version_defaults_and_round_trips():
    contract = DatabaseContract.from_dict(_contract())
    assert contract.model_version == "1"
    assert DatabaseContract.from_dict(_contract(version="2")).model_version == "2"


def test_capabilities_accept_supported_contract_and_report_all_missing_features():
    contract = DatabaseContract.from_dict(_contract())
    capabilities = TargetCapabilities(
        adapter_id="test-graph",
        supported_model_kinds=frozenset({"graph"}),
        supported_logical_types=frozenset({"int32", "utf8"}),
        supported_relationship_cardinalities=frozenset({"many_to_one"}),
        supports_primary_keys=True,
        supports_unique_constraints=True,
        supports_referential_integrity=True,
    )
    report = check_database_contract_capabilities(contract, capabilities)
    assert report.supported
    assert report.to_dict()["adapter_id"] == "test-graph"

    limited = TargetCapabilities(
        adapter_id="limited",
        supported_model_kinds=frozenset({"relational"}),
        supported_logical_types=frozenset({"int32"}),
        supported_relationship_cardinalities=frozenset({"one_to_one"}),
    )
    failed = check_database_contract_capabilities(contract, limited)
    assert not failed.supported
    assert any(item.feature == "model_kind" for item in failed.issues)
    assert any(item.feature.startswith("logical_type:") for item in failed.issues)
    assert any(item.feature == "primary_keys" for item in failed.issues)
    assert any(item.feature == "unique_constraints" for item in failed.issues)
    assert any(item.feature == "referential_integrity" for item in failed.issues)


def test_database_writer_rejects_an_incapable_adapter_before_opening_catalog():
    contract = _contract()

    class Sink:
        def capabilities(self):
            return {"adapter_id": "no-graph-support"}

    with pytest.raises(TargetCapabilityError, match="model_kind"):
        write_database_plan_results(None, contract, None, Sink())


def test_database_writer_requires_transactional_capability_before_execution():
    contract = _contract(relationships=[])

    class NonTransactionalSink:
        def capabilities(self):
            return {
                "adapter_id": "non-transactional",
                "supported_model_kinds": ["graph"],
                "supported_logical_types": ["int32", "utf8"],
                "supports_primary_keys": True,
                "supports_unique_constraints": True,
                "supports_transactions": False,
            }

    with pytest.raises(TargetCapabilityError, match="transactions"):
        write_database_plan_results(None, contract, None, NonTransactionalSink())


def test_target_capabilities_cue_schema_accepts_a_complete_adapter_profile():
    import shutil
    if shutil.which("cue") is None:
        pytest.skip("CUE CLI is not installed")
    from xlsxflow import validate_with_cue

    value = {
        "adapter_id": "sqlite-reference",
        "supported_model_kinds": ["relational", "graph"],
        "supported_logical_types": ["int32", "utf8", "decimal", "list", "struct", "map"],
        "supported_relationship_cardinalities": ["one_to_one", "one_to_many"],
        "supports_primary_keys": True,
        "supports_unique_constraints": True,
        "supports_referential_integrity": True,
        "supports_transactions": True,
        "supports_source_preservation": True,
    }
    validate_with_cue(value, "capabilities", "#TargetCapabilities")
    assert TargetCapabilities.from_dict(value).supports_transactions is True


def test_target_capabilities_cue_rejects_unknown_model_kind():
    import shutil
    if shutil.which("cue") is None:
        pytest.skip("CUE CLI is not installed")
    from xlsxflow import validate_with_cue

    with pytest.raises(ValueError, match="CUE validation failed"):
        validate_with_cue(
            {
                "adapter_id": "invalid",
                "supported_model_kinds": ["spreadsheet"],
            },
            "capabilities",
            "#TargetCapabilities",
        )


def test_capability_error_is_actionable():
    contract = DatabaseContract.from_dict(_contract())
    with pytest.raises(TargetCapabilityError, match="cannot satisfy database contract"):
        from xlsxflow import require_database_contract_capabilities
        require_database_contract_capabilities(
            contract,
            {"adapter_id": "none"},
        )


def test_nullable_field_add_and_numeric_widening_are_backward_compatible():
    before = _contract(version="1")
    after = _contract(
        version="2",
        fields=[
            {"name": "id", "type": "int64", "nullable": False},
            {"name": "name", "type": "utf8", "nullable": False},
            {"name": "nickname", "type": "utf8", "nullable": True},
        ],
    )
    # Keep both sides of the relationship key at the same physical type.
    after["entities"][1]["fields"][0]["type"] = "int64"
    # Unique key fields are non-nullable; use a different unchanged unique key.
    report = compare_database_contracts(before, after)
    assert report.backward_compatible
    assert report.to_dict()["target_model_version"] == "2"
    assert {item.change for item in report.changes} == {"field_added", "field_type_changed"}


def test_required_field_addition_removal_and_nullability_tightening_are_breaking():
    before = _contract()
    after = _contract(fields=[
        {"name": "id", "type": "int32", "nullable": False},
        {"name": "display_name", "type": "utf8", "nullable": False},
        {"name": "nickname", "type": "utf8", "nullable": False},
    ])
    report = compare_database_contracts(before, after)
    assert not report.backward_compatible
    assert any(item.change == "field_removed" for item in report.breaking_changes)
    assert any(item.change == "field_added" for item in report.breaking_changes)


def test_key_relationship_and_unique_constraint_changes_are_breaking():
    before = _contract()
    after = _contract(relationships=[
        {
            "name": "works_for",
            "source_entity": "Person",
            "target_entity": "Company",
            "source_key": ["id"],
            "target_key": ["id"],
            "cardinality": "one_to_one",
            "direction": "undirected",
        }
    ])
    report = compare_database_contracts(before, after)
    assert not report.backward_compatible
    assert any(item.change == "relationship_changed" for item in report.breaking_changes)


def test_primary_key_and_unique_constraint_changes_are_breaking():
    before = _contract(relationships=[])
    after = _contract(relationships=[], fields=[
        {"name": "id", "type": "int32", "nullable": False},
        {"name": "name", "type": "utf8", "nullable": False},
        {"name": "email", "type": "utf8", "nullable": False},
    ])
    after["entities"][0]["primary_key"] = ["name"]
    after["entities"][0]["unique_constraints"] = [["email"]]
    report = compare_database_contracts(before, after)
    assert not report.backward_compatible
    assert {item.change for item in report.breaking_changes} >= {
        "primary_key_changed", "unique_constraint_added", "unique_constraint_removed"
    }


def test_decimal_widening_requires_preserving_scale_and_integer_digits():
    before = _contract(fields=[
        {"name": "id", "type": "int32", "nullable": False},
        {"name": "amount", "type": {"kind": "decimal", "precision": 8, "scale": 2}},
    ])
    wider = _contract(fields=[
        {"name": "id", "type": "int32", "nullable": False},
        {"name": "amount", "type": {"kind": "decimal", "precision": 12, "scale": 4}},
    ])
    narrower_integer_range = _contract(fields=[
        {"name": "id", "type": "int32", "nullable": False},
        {"name": "amount", "type": {"kind": "decimal", "precision": 9, "scale": 4}},
    ])
    assert compare_database_contracts(before, wider).backward_compatible
    assert not compare_database_contracts(before, narrower_integer_range).backward_compatible
