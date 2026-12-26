from __future__ import annotations

import subprocess
import sys


def test_xlsxopc_import_is_independent_of_olecore():
    completed = subprocess.run(
        [
            sys.executable,
            "-c",
            "import sys, xlsxopc; "
            "assert not any(name == 'olecore' or name.startswith('olecore.') "
            "for name in sys.modules)",
        ],
        capture_output=True,
        text=True,
        check=False,
    )
    assert completed.returncode == 0, completed.stderr


def test_xlsxduckdb_import_is_independent_of_olecore():
    completed = subprocess.run(
        [
            sys.executable,
            "-c",
            "import sys, xlsxduckdb; "
            "assert not any(name == 'olecore' or name.startswith('olecore.') "
            "for name in sys.modules)",
        ],
        capture_output=True,
        text=True,
        check=False,
    )
    assert completed.returncode == 0, completed.stderr


def test_xlsx_to_duckdb_application_import_is_independent_of_olecore():
    completed = subprocess.run(
        [
            sys.executable,
            "-c",
            "import sys, applications.xlsx_to_duckdb.pipeline; "
            "assert not any(name == 'olecore' or name.startswith('olecore.') "
            "for name in sys.modules)",
        ],
        capture_output=True,
        text=True,
        check=False,
    )
    assert completed.returncode == 0, completed.stderr
