import pytest

from xlsxflow import DatabaseContract, validate_with_cue


def test_database_model_version_is_accepted_by_cue_schema_when_available():
    import shutil
    if shutil.which("cue") is None:
        pytest.skip("CUE CLI is not installed")
    definition = {
        "contract_version": "1",
        "model_version": "2",
        "model_kind": "document",
        "entities": [{
            "name": "Document",
            "fields": [{"name": "id", "type": "int64", "nullable": False}],
            "primary_key": ["id"],
        }],
    }
    validate_with_cue(definition, "database", "#DatabaseContract")
    assert DatabaseContract.from_dict(definition).model_version == "2"
