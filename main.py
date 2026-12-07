"""
main.py
-------
FastAPI web server & standalone desktop (.exe) launcher for KillExcel.
"""

from __future__ import annotations

import socket
import sys
import threading
import time
import webbrowser
from pathlib import Path
from typing import Any, Dict, Tuple

if hasattr(sys.stdout, "reconfigure"):
    try:
        sys.stdout.reconfigure(line_buffering=True)
    except Exception:
        pass

if __name__ == "__main__":
    print("Starting KillExcel Valuation Studio... Please wait a few seconds.", flush=True)

import uvicorn
from fastapi import FastAPI, HTTPException, Query
from fastapi.responses import FileResponse, Response
from fastapi.staticfiles import StaticFiles

from data_provider import fetch_company_data, search_companies
from engine import run_valuation_model
from excel_generator import generate_excel_workbook
from pdf_generator import generate_pdf_report


def get_resource_path(relative_path: str) -> Path:
    """Resolve asset paths seamlessly in both dev mode and PyInstaller .exe."""
    base = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
    return base / relative_path


app = FastAPI(title="KillExcel Valuation Studio", version="1.0.0")

STATIC_DIR = get_resource_path("static")
if STATIC_DIR.exists():
    app.mount("/static", StaticFiles(directory=str(STATIC_DIR)), name="static")

# In-memory TTL cache (10 min) so Excel/PDF downloads reuse the already-fetched model instantaneously
_CACHE: Dict[Tuple[str, int, str], Tuple[float, Dict[str, Any]]] = {}
_CACHE_TTL = 600.0


def _get_or_build_model(ticker: str, forecast_years: int, basis: str) -> Dict[str, Any]:
    clean_ticker = (ticker or "").strip().upper()
    if not clean_ticker:
        raise HTTPException(status_code=400, detail="Ticker symbol is required.")
    fy = 10 if int(forecast_years) == 10 else 5
    clean_basis = "Standalone" if (basis or "").strip().lower().startswith("stand") else "Consolidated"

    key = (clean_ticker, fy, clean_basis)
    now = time.time()
    cached = _CACHE.get(key)
    if cached and (now - cached[0]) < _CACHE_TTL:
        return cached[1]

    try:
        raw = fetch_company_data(clean_ticker, basis=clean_basis)
        model = run_valuation_model(raw, forecast_years=fy)
        _CACHE[key] = (now, model)
        return model
    except ValueError as ve:
        raise HTTPException(status_code=404, detail=str(ve))
    except Exception as exc:
        raise HTTPException(
            status_code=500,
            detail=f"Unable to build model for '{clean_ticker}'. Check internet connection or ticker symbol. ({exc})",
        )


@app.get("/")
def serve_home():
    index_file = STATIC_DIR / "index.html"
    if not index_file.exists():
        raise HTTPException(status_code=500, detail="Frontend assets missing.")
    return FileResponse(str(index_file))


@app.get("/api/health")
def health_check():
    return {"status": "ok", "app": "KillExcel"}


@app.get("/api/search")
def api_search(q: str = Query("", max_length=80)):
    return search_companies(q, limit=10)


@app.get("/api/analyze")
def api_analyze(
    ticker: str = Query(..., min_length=1, max_length=32),
    forecast_years: int = Query(5),
    basis: str = Query("Consolidated"),
):
    return _get_or_build_model(ticker, forecast_years, basis)


@app.get("/api/download/excel")
def api_download_excel(
    ticker: str = Query(..., min_length=1, max_length=32),
    forecast_years: int = Query(5),
    basis: str = Query("Consolidated"),
):
    model = _get_or_build_model(ticker, forecast_years, basis)
    xlsx_bytes = generate_excel_workbook(model)
    safe_name = "".join(c if c.isalnum() or c in "-_" else "_" for c in model["meta"]["ticker"])
    filename = f"{safe_name}_KillExcel_Valuation_{model['forecast_years']}Y.xlsx"
    return Response(
        content=xlsx_bytes,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )


@app.get("/api/download/pdf")
def api_download_pdf(
    ticker: str = Query(..., min_length=1, max_length=32),
    forecast_years: int = Query(5),
    basis: str = Query("Consolidated"),
):
    model = _get_or_build_model(ticker, forecast_years, basis)
    pdf_bytes = generate_pdf_report(model)
    safe_name = "".join(c if c.isalnum() or c in "-_" else "_" for c in model["meta"]["ticker"])
    filename = f"{safe_name}_Equity_Research_Report_{model['forecast_years']}Y.pdf"
    return Response(
        content=pdf_bytes,
        media_type="application/pdf",
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )


def _find_free_port(start: int = 8000, end: int = 8050) -> int:
    for port in range(start, end + 1):
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
            try:
                s.bind(("127.0.0.1", port))
                return port
            except OSError:
                continue
    return 8000


def launch_desktop_app() -> None:
    port = _find_free_port()
    url = f"http://127.0.0.1:{port}"

    print("=" * 64)
    print("  KillExcel — Automated Equity Research & Valuation Studio")
    print("=" * 64)
    print(f"  App URL : {url}")
    print("  Status  : Running locally (Internet needed only for live stock data)")
    print("  Note    : Keep this window open while using KillExcel.")
    print("            Press Ctrl+C or close this window to exit.")
    print("=" * 64)

    def _open_browser():
        time.sleep(1.3)
        try:
            webbrowser.open(url)
        except Exception:
            pass

    threading.Thread(target=_open_browser, daemon=True).start()
    uvicorn.run(app, host="127.0.0.1", port=port, log_level="warning")


if __name__ == "__main__":
    launch_desktop_app()
