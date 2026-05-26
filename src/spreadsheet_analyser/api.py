"""FastAPI service — spreadsheet-analyser."""
from __future__ import annotations

from typing import Any

from fastapi import FastAPI, File, HTTPException, UploadFile
from lens_contract import add_contract_routes, add_cors, upload_tempfile

from .analyser import SpreadsheetAnalyser
from .exceptions import SpreadsheetAnalyserError
from .manifest import MANIFEST
from .schemas import SpreadsheetAnalysis

_lens = SpreadsheetAnalyser()

app = FastAPI(
    title="spreadsheet-analyser",
    description="Formula-logic analysis for .xlsx/.xlsm",
    version=MANIFEST["version"],
    docs_url="/docs",
    redoc_url="/redoc",
)

# Family contract: GET /health + GET /manifest.
add_contract_routes(app, MANIFEST)
# CORS — env-driven: SPREADSHEET_ANALYSER_MODE=desktop or SPREADSHEET_ANALYSER_ALLOWED_ORIGINS.
add_cors(app, env_prefix="SPREADSHEET_ANALYSER")


@app.get("/")
async def root() -> dict[str, Any]:
    return {
        "service": "spreadsheet-analyser",
        "version": MANIFEST["version"],
        "status": "running",
        "endpoints": {"health": "/health", "manifest": "/manifest", "analyse": "/analyse"},
    }


@app.post("/analyse", response_model=SpreadsheetAnalysis)
async def analyse(
    file: UploadFile = File(..., description=".xlsx or .xlsm workbook"),
) -> SpreadsheetAnalysis:
    content = await file.read()
    if not content:
        raise HTTPException(status_code=422, detail="Empty file")
    with upload_tempfile(content, file.filename) as tmp_path:
        try:
            return _lens.analyse(tmp_path)
        except SpreadsheetAnalyserError as e:
            raise HTTPException(status_code=400, detail=str(e))
        except Exception as e:
            raise HTTPException(status_code=500, detail=str(e))
