"""
Tilos Travel — Rapor AI Web Paneli (FastAPI Backend)
"""
from __future__ import annotations

import io
from pathlib import Path
from urllib.parse import quote

from fastapi import FastAPI, File, HTTPException, UploadFile
from fastapi.responses import FileResponse, JSONResponse, StreamingResponse
from fastapi.staticfiles import StaticFiles

from app.excel_engine import build_filled_excel, parse_workbook

BASE_DIR = Path(__file__).resolve().parent.parent
STATIC_DIR = Path(__file__).resolve().parent / "static"
DEFAULT_EXCEL = BASE_DIR / "2026 YILLIK YOLCU.xlsx"

app = FastAPI(title="Tilos Travel • Rapor AI", version="1.0.0")
app.mount("/static", StaticFiles(directory=str(STATIC_DIR)), name="static")

# Aktif çalışma kitabı durumu (yeni dosya yüklendiğinde güncellenir)
ACTIVE_STATE: dict[str, object] = {
    "filename": DEFAULT_EXCEL.name,
    "bytes": None,  # None ise DEFAULT_EXCEL diskten okunur
    "parsed": None,
}


def _get_active_source() -> tuple[Path | bytes, str]:
    if ACTIVE_STATE["bytes"] is not None:
        return ACTIVE_STATE["bytes"], str(ACTIVE_STATE["filename"])
    if not DEFAULT_EXCEL.exists():
        raise HTTPException(status_code=404, detail="Varsayılan Excel dosyası bulunamadı. Lütfen bir .xlsx dosyası yükleyin.")
    return DEFAULT_EXCEL, DEFAULT_EXCEL.name


@app.get("/")
def serve_index() -> FileResponse:
    return FileResponse(STATIC_DIR / "index.html")


@app.get("/api/report")
def get_report() -> JSONResponse:
    try:
        source, filename = _get_active_source()
        data = parse_workbook(source, filename=filename)
        ACTIVE_STATE["parsed"] = data
        return JSONResponse(content=data)
    except HTTPException:
        raise
    except Exception as exc:
        raise HTTPException(status_code=400, detail=f"Excel analiz hatası: {exc}") from exc


@app.post("/api/upload")
async def upload_excel(file: UploadFile = File(...)) -> JSONResponse:
    if not file.filename or not file.filename.lower().endswith((".xlsx", ".xlsm")):
        raise HTTPException(status_code=400, detail="Lütfen geçerli bir .xlsx Excel dosyası yükleyin.")
    content = await file.read()
    if not content:
        raise HTTPException(status_code=400, detail="Yüklenen dosya boş.")
    try:
        data = parse_workbook(content, filename=file.filename)
    except Exception as exc:
        raise HTTPException(status_code=400, detail=f"Dosya okunamadı: {exc}") from exc

    ACTIVE_STATE["filename"] = file.filename
    ACTIVE_STATE["bytes"] = content
    ACTIVE_STATE["parsed"] = data
    return JSONResponse(content=data)


@app.post("/api/reset")
def reset_default() -> JSONResponse:
    ACTIVE_STATE["filename"] = DEFAULT_EXCEL.name
    ACTIVE_STATE["bytes"] = None
    ACTIVE_STATE["parsed"] = None
    return get_report()


@app.get("/api/export-excel")
def export_excel() -> StreamingResponse:
    source, filename = _get_active_source()
    try:
        out_bytes = build_filled_excel(source, filename=filename)
    except Exception as exc:
        raise HTTPException(status_code=500, detail=f"Excel oluşturma hatası: {exc}") from exc

    stem = Path(filename).stem
    out_name = f"{stem}_TABLO_DOLDURULMUS.xlsx"
    encoded = quote(out_name)
    return StreamingResponse(
        io.BytesIO(out_bytes),
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f"attachment; filename*=UTF-8''{encoded}"},
    )
