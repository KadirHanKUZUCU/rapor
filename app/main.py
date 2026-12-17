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
from app.rakip_sync import sync_rakip_analiz

BASE_DIR = Path(__file__).resolve().parent.parent
STATIC_DIR = Path(__file__).resolve().parent / "static"
DEFAULT_EXCEL = BASE_DIR / "2026 YILLIK YOLCU.xlsx"
DEFAULT_RAPOR_ANALIZI = BASE_DIR / "2026 YILLIK RAPOR ANALİZİ.xlsx"

app = FastAPI(title="Tilos Travel • Rapor AI", version="1.1.0")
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


@app.get("/api/rakip-analiz")
def get_rakip_analiz_preview() -> JSONResponse:
    """'2026 YILLIK RAPOR ANALİZİ.xlsx' -> 'Rakip Analiz' sekmesinin güncellenmiş Excel çıktısı verisi."""
    if not DEFAULT_RAPOR_ANALIZI.exists():
        raise HTTPException(status_code=404, detail="2026 YILLIK RAPOR ANALİZİ.xlsx dosyası bulunamadı.")
    source, source_name = _get_active_source()
    try:
        _bytes, preview = sync_rakip_analiz(
            source,
            DEFAULT_RAPOR_ANALIZI,
            source_name=source_name,
            target_name=DEFAULT_RAPOR_ANALIZI.name,
        )
        return JSONResponse(content=preview)
    except Exception as exc:
        raise HTTPException(status_code=500, detail=f"Rakip Analiz senkronizasyon hatası: {exc}") from exc


@app.get("/api/export-rapor-analizi")
def export_rapor_analizi() -> StreamingResponse:
    """Rakip Analiz sekmesi yeni verilerle güncellenmiş, diğer 7 sekmesi korunmuş Excel dosyasını indirir."""
    if not DEFAULT_RAPOR_ANALIZI.exists():
        raise HTTPException(status_code=404, detail="2026 YILLIK RAPOR ANALİZİ.xlsx dosyası bulunamadı.")
    source, source_name = _get_active_source()
    try:
        out_bytes, _preview = sync_rakip_analiz(
            source,
            DEFAULT_RAPOR_ANALIZI,
            source_name=source_name,
            target_name=DEFAULT_RAPOR_ANALIZI.name,
        )
    except Exception as exc:
        raise HTTPException(status_code=500, detail=f"Rapor Analizi oluşturma hatası: {exc}") from exc

    out_name = "2026 YILLIK RAPOR ANALİZİ_GUNCEL.xlsx"
    encoded = quote(out_name)
    return StreamingResponse(
        io.BytesIO(out_bytes),
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f"attachment; filename*=UTF-8''{encoded}"},
    )
