"""Integration tests for SpreadsheetAnalyser using openpyxl-built fixtures."""
from pathlib import Path

import pytest

from spreadsheet_analyser import SpreadsheetAnalyser, SpreadsheetAnalyserError
from spreadsheet_analyser.schemas import SpreadsheetAnalysis


def test_returns_spreadsheet_analysis(simple_formulas_workbook: Path):
    result = SpreadsheetAnalyser().analyse(simple_formulas_workbook)
    assert isinstance(result, SpreadsheetAnalysis)
    assert result.file_format == "xlsx"
    assert result.file_size > 0


def test_missing_file_raises():
    with pytest.raises(SpreadsheetAnalyserError, match="not found"):
        SpreadsheetAnalyser().analyse("/nope/does/not/exist.xlsx")


def test_unsupported_format_raises(tmp_path: Path):
    p = tmp_path / "thing.txt"
    p.write_text("hello")
    with pytest.raises(SpreadsheetAnalyserError, match="Unsupported format"):
        SpreadsheetAnalyser().analyse(p)


def test_empty_workbook(empty_workbook: Path):
    r = SpreadsheetAnalyser().analyse(empty_workbook)
    assert r.workbook.sheet_count == 1
    assert r.overall_formulas.count == 0
    assert r.overall_errors.error_cell_count == 0
    assert r.dependencies.circular_references == []


def test_formula_signals(simple_formulas_workbook: Path):
    r = SpreadsheetAnalyser().analyse(simple_formulas_workbook)
    f = r.overall_formulas
    assert f.count == 4
    assert f.constant_count == 3
    # 4 formulas / 7 non-empty cells ≈ 0.5714
    assert 0.55 < f.formula_percent < 0.60
    assert set(f.unique_functions) == {"IF", "SUM"}
    assert f.max_nesting_depth == 2
    # B3 is the longest: "=IF(SUM(A1:A3)>0,1,0)"
    assert f.longest_formula.startswith("=IF(SUM")
    assert f.longest_formula_length == len(f.longest_formula)


def test_hardcoded_magic_number_flagged(simple_formulas_workbook: Path):
    r = SpreadsheetAnalyser().analyse(simple_formulas_workbook)
    # B4 = "=A1*0.15" should be flagged
    samples = r.overall_formulas.hardcoded_numbers_in_formulas
    assert any("0.15" in s for s in samples)


def test_volatile_functions_detected(volatile_workbook: Path):
    r = SpreadsheetAnalyser().analyse(volatile_workbook)
    assert set(r.overall_formulas.volatile_functions) == {"NOW", "RAND", "INDIRECT"}


def test_cross_sheet_refs_counted(cross_sheet_workbook: Path):
    r = SpreadsheetAnalyser().analyse(cross_sheet_workbook)
    # Sheet1!A1 has Sheet2!B1 (1 ref); Sheet2!B1 has Sheet2!A1 (1 ref) → 2 total.
    assert r.dependencies.cross_sheet_refs == 2
    assert r.workbook.sheet_count == 2
    assert set(r.workbook.sheet_names) == {"Sheet1", "Sheet2"}


def test_chain_depth(cross_sheet_workbook: Path):
    r = SpreadsheetAnalyser().analyse(cross_sheet_workbook)
    # Sheet1!A1 → Sheet2!B1 → Sheet2!A1 → (leaf) — chain length 3.
    assert r.dependencies.max_chain_depth == 3


def test_circular_references_detected(circular_workbook: Path):
    r = SpreadsheetAnalyser().analyse(circular_workbook)
    cycles = r.dependencies.circular_references
    assert len(cycles) >= 1
    members = set(cycles[0])
    assert "Sheet1!A1" in members and "Sheet1!B1" in members


def test_error_cells_counted(error_cells_workbook: Path):
    r = SpreadsheetAnalyser().analyse(error_cells_workbook)
    e = r.overall_errors
    assert e.error_cell_count == 3
    assert e.error_cells.get("#REF!") == 2
    assert e.error_cells.get("#DIV/0!") == 1


def test_named_ranges(named_ranges_workbook: Path):
    r = SpreadsheetAnalyser().analyse(named_ranges_workbook)
    assert "TaxRate" in r.workbook.named_ranges


def test_charts_detected(charts_workbook: Path):
    r = SpreadsheetAnalyser().analyse(charts_workbook)
    assert r.workbook.charts_present is True
    assert r.workbook.chart_count >= 1


def test_per_sheet_breakdown(cross_sheet_workbook: Path):
    r = SpreadsheetAnalyser().analyse(cross_sheet_workbook)
    by_name = {s.name: s for s in r.sheets}
    assert by_name["Sheet1"].formulas.count == 1
    assert by_name["Sheet2"].formulas.count == 1
    assert by_name["Sheet2"].formulas.constant_count == 1  # A1=5
