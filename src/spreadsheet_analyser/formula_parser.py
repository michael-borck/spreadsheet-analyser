"""Lightweight Excel-formula tokenization.

Not a full Excel parser — pragmatic regex extraction for the signals we report.
"""
from __future__ import annotations

import re

# Functions Excel re-evaluates on every change — flagged as a hygiene/perf signal.
VOLATILE_FUNCTIONS = {
    "NOW", "TODAY", "RAND", "RANDBETWEEN",
    "OFFSET", "INDIRECT",
    "INFO", "CELL",
}

# All Excel cell-error literals.
ERROR_VALUES = {
    "#REF!", "#DIV/0!", "#VALUE!", "#N/A",
    "#NAME?", "#NULL!", "#NUM!",
}

# UPPER-case word immediately followed by `(` — Excel functions are always upper.
_FUNC_RE = re.compile(r"\b([A-Z][A-Z0-9_.]*)\s*\(")

# Sheet!Cell — either 'Quoted Sheet'!A1 or PlainSheet!A1
_SHEET_REF_RE = re.compile(
    r"(?:'([^']+)'|([A-Za-z_][\w]*))!"
)

# Sheet!Cell anchored to a cell coordinate (for dependency extraction).
_SHEET_CELL_REF_RE = re.compile(
    r"(?:'([^']+)'|([A-Za-z_][\w]*))!(\$?[A-Z]+\$?\d+)"
)

# Cell or range — A1, $A$1, A1:B2 — used to strip refs before number scanning.
_CELL_OR_RANGE_RE = re.compile(r"\$?[A-Z]+\$?\d+(?::\$?[A-Z]+\$?\d+)?")

# Same-sheet cell ref NOT preceded by `!` (so we don't double-count cross-sheet).
_SAME_SHEET_CELL_RE = re.compile(r"(?<!!)\b(\$?[A-Z]+\$?\d+)\b")

# Numeric literal — digits possibly with decimal. We strip refs first, so any
# remaining \d run is a literal. We don't treat 0 or 1 as "magic".
_NUMBER_RE = re.compile(r"-?\d+(?:\.\d+)?")


def _body(formula: str) -> str:
    """Return the formula body without the leading `=`."""
    if not formula:
        return ""
    return formula[1:] if formula.startswith("=") else formula


def parse_functions(formula: str) -> list[str]:
    """All function names used in the formula (UPPER-CASE, in source order, with repeats)."""
    return _FUNC_RE.findall(_body(formula))


def max_nesting_depth(formula: str) -> int:
    """Maximum parenthesis nesting depth (=IF(SUM(A1:A5)>0,1,0) → 2)."""
    depth = 0
    peak = 0
    for c in _body(formula):
        if c == "(":
            depth += 1
            if depth > peak:
                peak = depth
        elif c == ")":
            depth -= 1
    return peak


def sheet_refs(formula: str) -> list[str]:
    """Distinct *sheet names* referenced by `Sheet!X` patterns (with repeats)."""
    out: list[str] = []
    for m in _SHEET_REF_RE.finditer(_body(formula)):
        out.append(m.group(1) or m.group(2))
    return out


def volatile_functions(formula: str) -> list[str]:
    """Volatile functions invoked in this formula."""
    return [fn for fn in parse_functions(formula) if fn in VOLATILE_FUNCTIONS]


def hardcoded_numbers(formula: str) -> list[str]:
    """Numeric literals (other than 0/1) embedded directly in the formula.

    A rough hygiene signal: `=A1*0.15` is more brittle than `=A1*TaxRate`. We
    strip cell/range refs first so that the digits inside `A1`/`B2:C3` don't count.
    """
    body = _body(formula)
    stripped = _CELL_OR_RANGE_RE.sub(" ", body)
    nums = _NUMBER_RE.findall(stripped)
    return [n for n in nums if n not in ("0", "1", "0.0", "1.0", "-0", "-1")]


def extract_dependencies(formula: str, current_sheet: str) -> set[str]:
    """Return the set of cell-paths (`Sheet!A1`) this formula depends on.

    Cross-sheet refs use the explicit sheet name; bare refs are scoped to the
    formula's own sheet. References are normalised to drop `$` anchors so that
    `$A$1`, `$A1`, and `A1` resolve to the same node in the dependency graph.
    """
    body = _body(formula)
    deps: set[str] = set()

    # Cross-sheet refs first (and remove them so the bare-ref scan doesn't see the cell part).
    consumed_spans: list[tuple[int, int]] = []
    for m in _SHEET_CELL_REF_RE.finditer(body):
        sheet = m.group(1) or m.group(2)
        cell = m.group(3).replace("$", "")
        deps.add(f"{sheet}!{cell}")
        consumed_spans.append(m.span())

    # Mask the cross-sheet matches before scanning for same-sheet refs.
    if consumed_spans:
        out: list[str] = []
        last = 0
        for start, end in consumed_spans:
            out.append(body[last:start])
            out.append(" " * (end - start))
            last = end
        out.append(body[last:])
        masked = "".join(out)
    else:
        masked = body

    for m in _SAME_SHEET_CELL_RE.finditer(masked):
        cell = m.group(1).replace("$", "")
        deps.add(f"{current_sheet}!{cell}")

    return deps
