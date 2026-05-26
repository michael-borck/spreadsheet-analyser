"""HTTP smoke tests — the family contract surface."""
from pathlib import Path

from fastapi.testclient import TestClient

from spreadsheet_analyser.api import app
from spreadsheet_analyser.manifest import MANIFEST


client = TestClient(app)


def test_health():
    r = client.get("/health")
    assert r.status_code == 200
    body = r.json()
    assert body["status"] == "ok"
    assert body["version"] == MANIFEST["version"]


def test_manifest():
    r = client.get("/manifest")
    assert r.status_code == 200
    m = r.json()
    assert m["name"] == "spreadsheet-analyser"
    assert m["auto_routable"] is False
    assert ".xlsx" in m["extensions"]


def test_root_lists_endpoints():
    r = client.get("/")
    assert r.status_code == 200
    body = r.json()
    assert body["service"] == "spreadsheet-analyser"
    assert "analyse" in body["endpoints"]


def test_analyse_empty_returns_422():
    r = client.post("/analyse", files={"file": ("empty.xlsx", b"", "application/octet-stream")})
    assert r.status_code == 422


def test_analyse_unsupported_returns_400(tmp_path: Path):
    p = tmp_path / "x.txt"
    p.write_bytes(b"plain text")
    r = client.post("/analyse", files={"file": ("x.txt", p.read_bytes(), "text/plain")})
    assert r.status_code == 400


def test_analyse_real_workbook(simple_formulas_workbook: Path):
    r = client.post(
        "/analyse",
        files={"file": (simple_formulas_workbook.name, simple_formulas_workbook.read_bytes(), "application/octet-stream")},
    )
    assert r.status_code == 200
    body = r.json()
    assert body["file_format"] == "xlsx"
    assert body["overall_formulas"]["count"] == 4
    assert set(body["overall_formulas"]["unique_functions"]) == {"IF", "SUM"}
