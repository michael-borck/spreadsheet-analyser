# Basic usage

Formula-logic analysis for `.xlsx`/`.xlsm` workbooks — it reads the workbook's reasoning, not its data.

## Install

```bash
pip install spreadsheet-analyser
```

## CLI

```bash
spreadsheet-analyser workbook.xlsx
spreadsheet-analyser workbook.xlsx --json
```

## Python

```python
from spreadsheet_analyser import SpreadsheetAnalyser

result = SpreadsheetAnalyser().analyse("workbook.xlsx")
print(result.model_dump_json(indent=2))
```

## HTTP

```bash
spreadsheet-analyser serve --port 8011
curl -F file=@workbook.xlsx http://localhost:8011/analyse
```
