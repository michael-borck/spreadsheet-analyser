"""CLI smoke tests — argparse + run_contract_subcommands."""
import json
import subprocess
import sys
from pathlib import Path


def _run(*args, cwd: Path | None = None) -> subprocess.CompletedProcess:
    # Invoke via `python -m` so we don't depend on the entry-point being installed.
    return subprocess.run(
        [sys.executable, "-m", "spreadsheet_analyser.cli", *map(str, args)],
        capture_output=True,
        text=True,
        cwd=cwd,
    )


def test_cli_missing_file_nonzero(tmp_path: Path):
    r = _run(tmp_path / "nope.xlsx")
    assert r.returncode != 0
    assert "Error" in r.stderr or "not found" in r.stderr


def test_cli_bare_positional_analyse(simple_formulas_workbook: Path):
    r = _run(simple_formulas_workbook)
    assert r.returncode == 0, r.stderr
    assert "Formulas:" in r.stdout
    assert "Sheets:" in r.stdout


def test_cli_json_output(simple_formulas_workbook: Path):
    r = _run(simple_formulas_workbook, "--json")
    assert r.returncode == 0, r.stderr
    data = json.loads(r.stdout)
    assert data["overall_formulas"]["count"] == 4
    assert ".xlsx" in data["file_path"] or data["file_format"] == "xlsx"


def test_cli_manifest_subcommand():
    r = _run("manifest")
    assert r.returncode == 0, r.stderr
    data = json.loads(r.stdout)
    assert data["name"] == "spreadsheet-analyser"
