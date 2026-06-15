"""spreadsheet-analyser — formula-logic analysis for the lens family."""
from importlib.metadata import version as _v
from pathlib import Path

from .analyser import SpreadsheetAnalyser
from .exceptions import SpreadsheetAnalyserError
from .manifest import MANIFEST
from .schemas import (
    DependencySignals,
    ErrorSignals,
    FormulaSignals,
    SheetAnalysis,
    SpreadsheetAnalysis,
    StructureSignals,
    WorkbookStructure,
)

__version__ = _v("spreadsheet-analyser")
del _v


def analyse(path: str | Path) -> SpreadsheetAnalysis:
    """Analyse a workbook's formula logic from an .xlsx/.xlsm path."""
    return SpreadsheetAnalyser().analyse(Path(path))


__all__ = [
    "SpreadsheetAnalyser",
    "SpreadsheetAnalysis",
    "analyse",
    "MANIFEST",
    "__version__",
    "SpreadsheetAnalyserError",
    "SheetAnalysis",
    "FormulaSignals",
    "DependencySignals",
    "ErrorSignals",
    "StructureSignals",
    "WorkbookStructure",
]
