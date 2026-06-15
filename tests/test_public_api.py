"""Canonical public-surface checks for the lens family."""
import spreadsheet_analyser as sa
from spreadsheet_analyser import (
    MANIFEST,
    SpreadsheetAnalyser,
    SpreadsheetAnalysis,
    __version__,
    analyse,
)


def test_canonical_names_import():
    assert SpreadsheetAnalyser is not None
    assert SpreadsheetAnalysis is not None
    assert MANIFEST is not None


def test_analyse_is_callable():
    assert callable(analyse)


def test_manifest_name():
    assert MANIFEST["name"] == "spreadsheet-analyser"


def test_version_is_str():
    assert isinstance(__version__, str)


def test_names_in_all():
    for name in (
        "SpreadsheetAnalyser",
        "SpreadsheetAnalysis",
        "analyse",
        "MANIFEST",
        "__version__",
        "SpreadsheetAnalyserError",
    ):
        assert name in sa.__all__
