"""Unit tests for the formula tokenizer — fast, no openpyxl needed."""
from spreadsheet_analyser.formula_parser import (
    extract_dependencies,
    hardcoded_numbers,
    max_nesting_depth,
    parse_functions,
    sheet_refs,
    volatile_functions,
)


class TestParseFunctions:
    def test_empty(self):
        assert parse_functions("") == []

    def test_no_leading_equals(self):
        assert parse_functions("SUM(A1:A3)") == ["SUM"]

    def test_with_leading_equals(self):
        assert parse_functions("=SUM(A1:A3)") == ["SUM"]

    def test_nested(self):
        assert parse_functions("=IF(SUM(A1:A3)>0,1,0)") == ["IF", "SUM"]

    def test_repeated_kept(self):
        # Source-order with repeats — caller aggregates to a set.
        assert parse_functions("=IF(A1,SUM(B1:B3),SUM(C1:C3))") == ["IF", "SUM", "SUM"]


class TestMaxNestingDepth:
    def test_empty(self):
        assert max_nesting_depth("") == 0

    def test_no_parens(self):
        assert max_nesting_depth("=A1+B1") == 0

    def test_flat(self):
        assert max_nesting_depth("=SUM(A1:A3)") == 1

    def test_nested(self):
        assert max_nesting_depth("=IF(SUM(A1:A3)>0,1,0)") == 2

    def test_deeply_nested(self):
        assert max_nesting_depth("=IF(AND(OR(A1,B1),C1),SUM(D1:D3),0)") == 3


class TestSheetRefs:
    def test_plain(self):
        assert sheet_refs("=Sheet2!A1+Sheet3!B1") == ["Sheet2", "Sheet3"]

    def test_quoted(self):
        assert sheet_refs("='My Sheet'!A1+Sheet2!B1") == ["My Sheet", "Sheet2"]

    def test_none(self):
        assert sheet_refs("=SUM(A1:A3)") == []


class TestVolatileFunctions:
    def test_now(self):
        assert volatile_functions("=NOW()") == ["NOW"]

    def test_indirect(self):
        assert volatile_functions("=INDIRECT(\"A1\")") == ["INDIRECT"]

    def test_none(self):
        assert volatile_functions("=SUM(A1:A3)") == []


class TestHardcodedNumbers:
    def test_magic_factor(self):
        # Cell refs stripped, then 0.15 detected.
        assert hardcoded_numbers("=A1*0.15") == ["0.15"]

    def test_zero_and_one_ignored(self):
        # 0 and 1 are common enough not to count as "magic".
        assert hardcoded_numbers("=IF(A1>0,1,0)") == []

    def test_no_numbers(self):
        assert hardcoded_numbers("=SUM(A1:A3)") == []

    def test_cell_ref_digits_dont_count(self):
        # The "1" and "3" inside A1:A3 are cell-ref digits, not literals.
        assert hardcoded_numbers("=SUM(A1:A3)+B1") == []


class TestExtractDependencies:
    def test_same_sheet_simple(self):
        deps = extract_dependencies("=A1+B1", "Sheet1")
        assert deps == {"Sheet1!A1", "Sheet1!B1"}

    def test_absolute_refs_normalised(self):
        deps = extract_dependencies("=$A$1+$B1+A$2", "Sheet1")
        assert deps == {"Sheet1!A1", "Sheet1!B1", "Sheet1!A2"}

    def test_cross_sheet(self):
        deps = extract_dependencies("=Sheet2!A1+B1", "Sheet1")
        assert deps == {"Sheet2!A1", "Sheet1!B1"}

    def test_quoted_sheet(self):
        deps = extract_dependencies("='My Sheet'!A1", "Sheet1")
        assert deps == {"My Sheet!A1"}
