"""Shared fixtures — workbook factories so tests stay self-contained (no binary fixtures on disk)."""
from __future__ import annotations

from pathlib import Path

import pytest
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.workbook.defined_name import DefinedName


@pytest.fixture
def empty_workbook(tmp_path: Path) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    p = tmp_path / "empty.xlsx"
    wb.save(p)
    return p


@pytest.fixture
def simple_formulas_workbook(tmp_path: Path) -> Path:
    """Workbook with a mix of constants, formulas, multiple functions, and a magic number."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    # Constants
    ws["A1"] = 10
    ws["A2"] = 20
    ws["A3"] = 30
    # Formulas
    ws["B1"] = "=SUM(A1:A3)"           # SUM, depth 1
    ws["B2"] = "=IF(A1>5,A2*2,A3)"     # IF, depth 1
    ws["B3"] = "=IF(SUM(A1:A3)>0,1,0)" # IF + SUM, depth 2
    ws["B4"] = "=A1*0.15"              # hardcoded magic number (0.15)
    p = tmp_path / "simple_formulas.xlsx"
    wb.save(p)
    return p


@pytest.fixture
def volatile_workbook(tmp_path: Path) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws["A1"] = "=NOW()"
    ws["A2"] = "=RAND()"
    ws["A3"] = "=INDIRECT(\"A1\")"
    ws["A4"] = "=SUM(A1:A3)"  # not volatile
    p = tmp_path / "volatile.xlsx"
    wb.save(p)
    return p


@pytest.fixture
def cross_sheet_workbook(tmp_path: Path) -> Path:
    """Sheet1!A1 depends on Sheet2!B1, which depends on Sheet2!A1 — chain depth 3."""
    wb = Workbook()
    s1 = wb.active
    s1.title = "Sheet1"
    s2 = wb.create_sheet("Sheet2")
    s2["A1"] = 5
    s2["B1"] = "=Sheet2!A1*2"
    s1["A1"] = "=Sheet2!B1+10"
    p = tmp_path / "cross_sheet.xlsx"
    wb.save(p)
    return p


@pytest.fixture
def circular_workbook(tmp_path: Path) -> Path:
    """A1 → B1 → A1 — a direct cycle."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws["A1"] = "=B1+1"
    ws["B1"] = "=A1+1"
    p = tmp_path / "circular.xlsx"
    wb.save(p)
    return p


@pytest.fixture
def error_cells_workbook(tmp_path: Path) -> Path:
    """Cells containing literal Excel error values (as recorded values, not formula evaluations)."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws["A1"] = "#REF!"
    ws["A2"] = "#DIV/0!"
    ws["A3"] = "#REF!"
    ws["A4"] = "ok"
    p = tmp_path / "errors.xlsx"
    wb.save(p)
    return p


@pytest.fixture
def named_ranges_workbook(tmp_path: Path) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws["A1"] = 42
    wb.defined_names["TaxRate"] = DefinedName("TaxRate", attr_text="Sheet1!$A$1")
    p = tmp_path / "named.xlsx"
    wb.save(p)
    return p


@pytest.fixture
def charts_workbook(tmp_path: Path) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    for i, v in enumerate([1, 3, 2, 5, 4], start=1):
        ws.cell(row=i, column=1, value=v)
    chart = BarChart()
    chart.add_data(Reference(ws, min_col=1, min_row=1, max_row=5), titles_from_data=False)
    ws.add_chart(chart, "C1")
    p = tmp_path / "charts.xlsx"
    wb.save(p)
    return p
