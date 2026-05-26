"""Pydantic schemas for spreadsheet-analyser output."""
from __future__ import annotations

from pydantic import BaseModel, Field


class FormulaSignals(BaseModel):
    """Per-sheet or workbook-wide formula signals."""

    count: int = 0
    constant_count: int = 0
    formula_percent: float = Field(0.0, description="formulas / (formulas + constants), 0–1")
    unique_functions: list[str] = Field(default_factory=list)
    max_nesting_depth: int = 0
    longest_formula: str = ""
    longest_formula_length: int = 0
    volatile_functions: list[str] = Field(
        default_factory=list,
        description="NOW/TODAY/RAND/RANDBETWEEN/OFFSET/INDIRECT/INFO/CELL — recompute on every change",
    )
    hardcoded_numbers_in_formulas: list[str] = Field(
        default_factory=list,
        description="Formulas containing numeric literals other than 0/1 after stripping refs (hygiene smell). Sample, capped.",
    )


class DependencySignals(BaseModel):
    """Workbook-wide formula dependency signals."""

    cross_sheet_refs: int = 0
    max_chain_depth: int = 0
    circular_references: list[list[str]] = Field(
        default_factory=list,
        description="Cycles as cell-path lists (e.g. ['Sheet1!A1', 'Sheet1!B1', 'Sheet1!A1']).",
    )


class ErrorSignals(BaseModel):
    """Error-cell signals."""

    error_cells: dict[str, int] = Field(
        default_factory=dict,
        description="Count by error type (#REF!, #DIV/0!, #VALUE!, #N/A, #NAME?, #NULL!, #NUM!).",
    )
    error_cell_count: int = 0


class StructureSignals(BaseModel):
    """Per-sheet shape/size."""

    used_rows: int = 0
    used_cols: int = 0
    cell_count: int = 0


class SheetAnalysis(BaseModel):
    """Per-sheet aggregate."""

    name: str
    structure: StructureSignals
    formulas: FormulaSignals
    errors: ErrorSignals


class WorkbookStructure(BaseModel):
    """Workbook-level structure."""

    sheet_count: int = 0
    sheet_names: list[str] = Field(default_factory=list)
    named_ranges: list[str] = Field(default_factory=list)
    tables: list[str] = Field(default_factory=list)
    chart_count: int = 0
    charts_present: bool = False


class SpreadsheetAnalysis(BaseModel):
    """Top-level result returned by SpreadsheetAnalyser.analyse()."""

    file_path: str
    file_size: int
    file_format: str
    workbook: WorkbookStructure
    sheets: list[SheetAnalysis]
    overall_formulas: FormulaSignals
    overall_errors: ErrorSignals
    dependencies: DependencySignals
