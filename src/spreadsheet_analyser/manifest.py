"""Capability manifest for the lens family (consumed by auto-analyser)."""
from __future__ import annotations

from lens_contract import make_manifest

# Explicit-only: .xlsx already auto-routes to records-analyser (for data values),
# so this member must be invoked deliberately for the formula-logic interpretation.
MANIFEST = make_manifest(
    name="spreadsheet-analyser",
    accepts=["spreadsheet", "workbook", "formulas"],
    extensions=[".xlsx", ".xlsm"],
    auto_routable=False,
    produces="SpreadsheetAnalysis",
)
