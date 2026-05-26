"""Core spreadsheet analyser — openpyxl-based formula-logic extraction."""
from __future__ import annotations

from pathlib import Path

from openpyxl import load_workbook

from .exceptions import SpreadsheetAnalyserError
from .formula_parser import (
    ERROR_VALUES,
    extract_dependencies,
    hardcoded_numbers,
    max_nesting_depth,
    parse_functions,
    sheet_refs,
    volatile_functions,
)
from .schemas import (
    DependencySignals,
    ErrorSignals,
    FormulaSignals,
    SheetAnalysis,
    SpreadsheetAnalysis,
    StructureSignals,
    WorkbookStructure,
)

# Cap how many "hardcoded magic number" formulas we keep in the response so the
# payload stays bounded on huge workbooks. The count is implicit in the list size.
_HARDCODED_SAMPLE_CAP = 20

_SUPPORTED_FORMATS = {"xlsx", "xlsm"}


class SpreadsheetAnalyser:
    """Read a workbook's formula logic (not its computed values)."""

    def analyse(self, path: str | Path) -> SpreadsheetAnalysis:
        path = Path(path)
        if not path.exists():
            raise SpreadsheetAnalyserError(f"File not found: {path}")

        suffix = path.suffix.lower().lstrip(".")
        if suffix not in _SUPPORTED_FORMATS:
            raise SpreadsheetAnalyserError(
                f"Unsupported format: .{suffix} (supported: {sorted(_SUPPORTED_FORMATS)})"
            )

        try:
            wb = load_workbook(path, data_only=False, read_only=False)
        except Exception as e:  # openpyxl raises a zoo of exception types
            raise SpreadsheetAnalyserError(f"Failed to open workbook: {e}") from e

        sheets: list[SheetAnalysis] = []
        all_formula_texts: list[str] = []
        constant_total = 0
        all_error_cells: dict[str, int] = {}
        cross_sheet_ref_count = 0
        deps_graph: dict[str, set[str]] = {}

        for ws in wb.worksheets:
            sheet_name = ws.title
            used_rows = ws.max_row or 0
            used_cols = ws.max_column or 0

            sheet_formula_texts: list[str] = []
            sheet_constant = 0
            sheet_errors: dict[str, int] = {}

            for row in ws.iter_rows():
                for cell in row:
                    val = cell.value
                    if val is None:
                        continue
                    if _is_formula(cell, val):
                        formula_text = val if isinstance(val, str) else str(val)
                        sheet_formula_texts.append(formula_text)
                        all_formula_texts.append(formula_text)
                        cross_sheet_ref_count += len(sheet_refs(formula_text))
                        deps_graph[f"{sheet_name}!{cell.coordinate}"] = (
                            extract_dependencies(formula_text, sheet_name)
                        )
                    elif isinstance(val, str) and val in ERROR_VALUES:
                        sheet_errors[val] = sheet_errors.get(val, 0) + 1
                        all_error_cells[val] = all_error_cells.get(val, 0) + 1
                    else:
                        sheet_constant += 1
                        constant_total += 1

            sheets.append(
                SheetAnalysis(
                    name=sheet_name,
                    structure=StructureSignals(
                        used_rows=used_rows,
                        used_cols=used_cols,
                        cell_count=used_rows * used_cols,
                    ),
                    formulas=_aggregate_formulas(sheet_formula_texts, sheet_constant),
                    errors=ErrorSignals(
                        error_cells=sheet_errors,
                        error_cell_count=sum(sheet_errors.values()),
                    ),
                )
            )

        workbook_structure = WorkbookStructure(
            sheet_count=len(wb.worksheets),
            sheet_names=[ws.title for ws in wb.worksheets],
            named_ranges=_named_ranges(wb),
            tables=_workbook_tables(wb),
            chart_count=_chart_count(wb),
            charts_present=_chart_count(wb) > 0,
        )

        cycles = _detect_cycles(deps_graph)
        max_chain = _max_chain_depth(deps_graph, cycles)

        return SpreadsheetAnalysis(
            file_path=str(path),
            file_size=path.stat().st_size,
            file_format=suffix,
            workbook=workbook_structure,
            sheets=sheets,
            overall_formulas=_aggregate_formulas(all_formula_texts, constant_total),
            overall_errors=ErrorSignals(
                error_cells=all_error_cells,
                error_cell_count=sum(all_error_cells.values()),
            ),
            dependencies=DependencySignals(
                cross_sheet_refs=cross_sheet_ref_count,
                max_chain_depth=max_chain,
                circular_references=cycles,
            ),
        )


def _is_formula(cell, val) -> bool:
    """openpyxl exposes formulas via either `data_type == 'f'` or a leading `=` string."""
    if getattr(cell, "data_type", None) == "f":
        return True
    return isinstance(val, str) and val.startswith("=")


def _aggregate_formulas(formulas: list[str], constant_count: int) -> FormulaSignals:
    if not formulas:
        return FormulaSignals(constant_count=constant_count)

    functions: set[str] = set()
    deepest = 0
    longest = ""
    volatile_seen: set[str] = set()
    hardcoded_samples: list[str] = []

    for f in formulas:
        for fn in parse_functions(f):
            functions.add(fn)
        d = max_nesting_depth(f)
        if d > deepest:
            deepest = d
        if len(f) > len(longest):
            longest = f
        for v in volatile_functions(f):
            volatile_seen.add(v)
        if hardcoded_numbers(f) and len(hardcoded_samples) < _HARDCODED_SAMPLE_CAP:
            hardcoded_samples.append(f)

    total = len(formulas) + constant_count
    pct = (len(formulas) / total) if total else 0.0

    return FormulaSignals(
        count=len(formulas),
        constant_count=constant_count,
        formula_percent=round(pct, 4),
        unique_functions=sorted(functions),
        max_nesting_depth=deepest,
        longest_formula=longest,
        longest_formula_length=len(longest),
        volatile_functions=sorted(volatile_seen),
        hardcoded_numbers_in_formulas=hardcoded_samples,
    )


def _named_ranges(wb) -> list[str]:
    """openpyxl exposes defined names as a DefinedNameDict; treat empty as []."""
    try:
        return sorted(wb.defined_names)
    except Exception:
        return []


def _workbook_tables(wb) -> list[str]:
    """Excel "Tables" (ListObjects) per sheet — return their display names."""
    names: list[str] = []
    for ws in wb.worksheets:
        tables = getattr(ws, "tables", None) or {}
        try:
            names.extend(tables.keys())
        except AttributeError:  # older openpyxl shapes
            try:
                names.extend([t.name for t in tables])
            except Exception:
                pass
    return sorted(set(names))


def _chart_count(wb) -> int:
    """Best-effort chart count across sheets (openpyxl's `_charts` attr is internal but stable)."""
    total = 0
    for ws in wb.worksheets:
        total += len(getattr(ws, "_charts", []) or [])
    return total


def _detect_cycles(graph: dict[str, set[str]]) -> list[list[str]]:
    """Return a list of cycles (each as a cell-path list ending where it started).

    Iterative DFS so we don't blow the stack on deep workbook chains.
    """
    cycles: list[list[str]] = []
    seen_cycles: set[tuple[str, ...]] = set()
    fully_visited: set[str] = set()

    for start in list(graph.keys()):
        if start in fully_visited:
            continue
        # (node, deps-iterator)
        stack: list[tuple[str, iter]] = [(start, iter(sorted(graph.get(start, ()))))]
        on_path: list[str] = [start]
        on_path_set: set[str] = {start}

        while stack:
            node, it = stack[-1]
            advanced = False
            for nxt in it:
                if nxt in on_path_set:
                    # Cycle: take the slice from where nxt first appeared.
                    idx = on_path.index(nxt)
                    cyc = on_path[idx:] + [nxt]
                    key = tuple(sorted(set(cyc)))
                    if key not in seen_cycles:
                        seen_cycles.add(key)
                        cycles.append(cyc)
                    continue
                if nxt in fully_visited:
                    continue
                # Descend
                on_path.append(nxt)
                on_path_set.add(nxt)
                stack.append((nxt, iter(sorted(graph.get(nxt, ())))))
                advanced = True
                break
            if not advanced:
                fully_visited.add(node)
                on_path.pop()
                on_path_set.discard(node)
                stack.pop()

    return cycles


def _max_chain_depth(graph: dict[str, set[str]], cycles: list[list[str]]) -> int:
    """Longest dependency chain (number of nodes), cycle-safe via memoisation."""
    if not graph:
        return 0
    in_cycle: set[str] = {n for c in cycles for n in c}
    memo: dict[str, int] = {}
    visiting: set[str] = set()

    def depth(node: str) -> int:
        if node in memo:
            return memo[node]
        if node in visiting:
            return 0  # would re-enter a cycle
        visiting.add(node)
        deps = graph.get(node, set())
        # Skip cycle-internal edges so a 3-cycle doesn't read as infinite depth.
        deps = {d for d in deps if not (node in in_cycle and d in in_cycle)}
        memo[node] = 1 if not deps else 1 + max(depth(d) for d in deps)
        visiting.discard(node)
        return memo[node]

    return max(depth(n) for n in graph)
