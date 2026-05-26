"""CLI entry point for spreadsheet-analyser.

Usage:
  spreadsheet-analyser budget.xlsx
  spreadsheet-analyser budget.xlsx --json
  spreadsheet-analyser serve
  spreadsheet-analyser serve --port 8011 --host 0.0.0.0
  spreadsheet-analyser manifest
"""
from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path


def main() -> None:
    from lens_contract import run_contract_subcommands

    from .manifest import MANIFEST

    # `serve` and `manifest` — the family's shared subcommands (lens-contract).
    if run_contract_subcommands(
        MANIFEST,
        app_path="spreadsheet_analyser.api:app",
        default_port=8011,
        env_prefix="SPREADSHEET_ANALYSER",
    ):
        return

    parser = argparse.ArgumentParser(
        prog="spreadsheet-analyser",
        description="Formula-logic analysis for .xlsx/.xlsm workbooks",
        epilog="subcommands: `serve` (HTTP API on port 8011), `manifest` (capability manifest)",
    )
    parser.add_argument("file", type=Path, help=".xlsx or .xlsm file to analyse")
    parser.add_argument("--json", action="store_true", dest="as_json", help="Output raw JSON")
    args = parser.parse_args()

    _cmd_analyse(args)


def _cmd_analyse(args) -> None:
    from .analyser import SpreadsheetAnalyser
    from .exceptions import SpreadsheetAnalyserError

    try:
        result = SpreadsheetAnalyser().analyse(args.file)
    except SpreadsheetAnalyserError as e:
        if args.as_json:
            print(json.dumps({"error": str(e)}), file=sys.stderr)
        else:
            print(f"Error: {e}", file=sys.stderr)
        sys.exit(1)

    if args.as_json:
        print(result.model_dump_json(indent=2))
        return

    _print_summary(result)


def _print_summary(result) -> None:
    print(f"File:      {result.file_path}")
    print(f"Format:    .{result.file_format}  ({result.file_size:,} bytes)")
    print(f"Sheets:    {result.workbook.sheet_count}  ({', '.join(result.workbook.sheet_names)})")
    f = result.overall_formulas
    print(f"Formulas:  {f.count}  ({f.formula_percent:.0%} of {f.count + f.constant_count} non-empty cells)")
    if f.unique_functions:
        print(f"Functions: {', '.join(f.unique_functions)}")
    print(f"Max depth: {f.max_nesting_depth}")
    if f.volatile_functions:
        print(f"Volatile:  {', '.join(f.volatile_functions)}")
    if f.hardcoded_numbers_in_formulas:
        n = len(f.hardcoded_numbers_in_formulas)
        print(f"Hardcoded: {n} formula{'s' if n != 1 else ''} contain magic numbers")
    deps = result.dependencies
    if deps.cross_sheet_refs:
        print(f"X-sheet:   {deps.cross_sheet_refs} cross-sheet references")
    print(f"Chain:     max dependency depth = {deps.max_chain_depth}")
    if deps.circular_references:
        print(f"Cycles:    {len(deps.circular_references)} circular reference(s)")
        for cyc in deps.circular_references[:5]:
            print(f"             - {' → '.join(cyc)}")
    if result.overall_errors.error_cell_count:
        print(f"Errors:    {result.overall_errors.error_cell_count} cell(s): {dict(result.overall_errors.error_cells)}")
    if result.workbook.named_ranges:
        print(f"Names:     {', '.join(result.workbook.named_ranges)}")
    if result.workbook.charts_present:
        print(f"Charts:    {result.workbook.chart_count}")


if __name__ == "__main__":
    main()
