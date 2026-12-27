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


def test_olecore_exposes_only_generic_ole_and_cfb_apis():
    completed = subprocess.run(
        [
            sys.executable,
            "-c",
            "import olecore; "
            "assert hasattr(olecore, 'read_cfb_catalog'); "
            "assert hasattr(olecore, 'parse_ole'); "
            "assert not hasattr(olecore, 'parse_document'); "
            "assert not hasattr(olecore, 'parse_msg'); "
            "assert not hasattr(olecore, 'parse_msi'); "
            "assert not hasattr(olecore, 'parse_vba'); "
            "assert not hasattr(olecore, 'OleFormatRegistry')",
        ],
        capture_output=True, text=True, check=False,
    )
    assert completed.returncode == 0, completed.stderr


def test_xlsxcontract_import_is_independent_of_database_and_ole_adapters():
    completed = subprocess.run(
        [
            sys.executable,
            "-c",
            "import sys, xlsxcontract; "
            "assert not any(name == 'duckdb' or name.startswith('duckdb.') for name in sys.modules); "
            "assert not any(name == 'olecore' or name.startswith('olecore.') for name in sys.modules); "
            "assert not any(name == 'xlsxduckdb' or name.startswith('xlsxduckdb.') for name in sys.modules)",
        ],
        capture_output=True, text=True, check=False,
    )
    assert completed.returncode == 0, completed.stderr
