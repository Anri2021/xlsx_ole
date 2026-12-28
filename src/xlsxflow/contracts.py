"""CUE schema discovery and optional runtime validation."""
from __future__ import annotations

from dataclasses import asdict, is_dataclass
import json
import shutil
import subprocess
import tempfile
from importlib import resources
from pathlib import Path
from typing import Any


_SCHEMA_NAMES = {"catalog", "target", "mapping", "plan", "database", "capabilities"}


def cue_schema_path(name: str) -> Any:
    """Return the packaged CUE schema resource for catalog, target, or mapping."""
    if name not in _SCHEMA_NAMES:
        raise ValueError(f"unknown CUE schema {name!r}; expected one of {sorted(_SCHEMA_NAMES)}")
    return resources.files("xlsxflow").joinpath("schemas", f"{name}.cue")


def _json_default(value: Any) -> Any:
    if isinstance(value, bytes):
        import base64
        return base64.b64encode(value).decode("ascii")
    if hasattr(value, "isoformat"):
        return value.isoformat()
    raise TypeError(f"cannot encode {type(value).__name__} as contract JSON")


def validate_with_cue(
    value: Any,
    schema: str,
    definition: str,
    *,
    executable: str = "cue",
) -> None:
    """Validate a JSON-compatible value against a packaged CUE definition.

    Requires the official CUE CLI on PATH. This keeps the Python runtime free
    from a mandatory Go/CUE dependency while making the same schemas executable
    in CI, build pipelines, and destination adapters.
    """
    binary = shutil.which(executable)
    if binary is None:
        raise RuntimeError(
            "CUE validation requires the CUE CLI. Install CUE and ensure "
            "'cue' is available on PATH."
        )
    if is_dataclass(value):
        value = asdict(value)
    schema_resource = cue_schema_path(schema)
    with resources.as_file(schema_resource) as schema_path:
        with tempfile.TemporaryDirectory(prefix="xlsxflow-cue-") as folder:
            data_path = Path(folder) / "contract.json"
            data_path.write_text(
                json.dumps(value, default=_json_default, ensure_ascii=False),
                encoding="utf-8",
            )
            completed = subprocess.run(
                [
                    binary, "vet", "-c", "-d", definition,
                    str(schema_path), str(data_path),
                ],
                capture_output=True,
                text=True,
                check=False,
            )
    if completed.returncode:
        detail = completed.stderr.strip() or completed.stdout.strip()
        raise ValueError(f"CUE validation failed for {definition}: {detail}")
