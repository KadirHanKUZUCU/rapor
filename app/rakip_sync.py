"""
Tilos Travel — '2026 YILLIK RAPOR ANALİZİ.xlsx' içindeki 'Rakip Analiz' sekmesini
'2026 YILLIK YOLCU.xlsx' verileriyle sıfırdan güncelleyen senkronizasyon motoru.
"""
from __future__ import annotations

import io
from copy import copy
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from app.excel_engine import ROUTE_BLOCKS, _detect_month_sheets, _discover_block_firms, _is_tilos, _to_int, parse_workbook

# Bölüm 2: Günlük Firma Toplamları satır eşlemesi (Rakip Analiz satırı -> Kaynak ay satırı, route, firma)
DAILY_SUMMARY_ROWS = [
    # (rakip_analiz_row, route_label, firm_name)  -- kaynak ay sayfasında row = rakip_analiz_row - 2
    (22, "FETHİYE - RODOS", "Tilos Travel"),
    (23, "FETHİYE - RODOS", "İdo akdeniz"),
    (26, "KUŞADASI - SAMOS", "Tilos Travel"),
    (27, "KUŞADASI - SAMOS", "Meander Ptg"),
    (28, "KUŞADASI - SAMOS", "Meander"),
    (29, "KUŞADASI - SAMOS", "İdo akdeniz Ptg"),
    (30, "KUŞADASI - SAMOS", "İdo akdeniz"),
    (33, "BODRUM - KOS", "Tilos Travel"),
    (34, "BODRUM - KOS", "Yeşil Marmaris"),
    (35, "BODRUM - KOS", "Asım Kaptan"),
    (36, "BODRUM - KOS", "Apollon"),
    (37, "BODRUM - KOS", "Turyol"),
    (38, "BODRUM - KOS", "Dentur"),
    (39, "BODRUM - KOS", "İdo akdeniz"),
    (42, "ÇEŞME - SAKIZ", "Tilos Travel"),
    (45, "BODRUM - LEROS", "Tilos Travel"),
    (46, "BODRUM - LEROS", "İdo akdeniz"),
]

DAILY_HEADER_ROWS = [21, 25, 32, 41, 44]

# Bölüm 4: Firma sırası (Rakip Analiz R113..R122)
OVERALL_FIRM_ROWS = [
    (113, "Tilos Travel"),
    (114, "Yeşil Marmaris"),
    (115, "Asım Kaptan"),
    (116, "Apollon"),
    (117, "Turyol"),
    (118, "Dentur"),
    (119, "Meander Ptg"),
    (120, "Meander"),
    (121, "İdo akdeniz Ptg"),
    (122, "İdo akdeniz"),
]


def _copy_cell_style(src_cell, dst_cell) -> None:
    if src_cell.has_style:
        dst_cell.font = copy(src_cell.font)
        dst_cell.fill = copy(src_cell.fill)
        dst_cell.border = copy(src_cell.border)
        dst_cell.alignment = copy(src_cell.alignment)
        dst_cell.number_format = src_cell.number_format


def _norm_key(hat: str, yon: str, firma: str) -> tuple[str, str, str]:
    return (
        str(hat or "").strip().lower(),
        str(yon or "").strip().lower(),
        str(firma or "").strip().lower(),
    )


def _extract_source_daily_and_sefer(
    src_wb: openpyxl.Workbook,
    month_sheets: list[dict[str, str]],
    target_sefer_template: list[tuple[int, str, str, str]],
) -> tuple[dict[tuple[str, str], list[int]], list[dict[str, Any]]]:
    """
    12 ay sayfasından:
      1) Bölüm 2 (Günlük Firma Toplamları, 1..31. gün) toplamlarını
      2) Bölüm 3 (Hat ve Firma Bazında Günlük Karşılaştırma, 1..31. gün) toplamlarını
    pozisyonel sütun eşlemesiyle (HAZİRAN string/yanlış tarih hatasından etkilenmeden!) çıkarır.
    """
    # 1) Günlük firma toplamları (1..31)
    daily_totals: dict[tuple[str, str], list[int]] = {}
    for _, r_label, fname in DAILY_SUMMARY_ROWS:
        daily_totals[(r_label, fname)] = [0] * 31

    for m_info in month_sheets:
        ws = src_wb[m_info["sheet_name"]]
        cur_route = None
        day_cols: list[tuple[int, int]] = []  # (day_idx_0_based, col_idx)
        for r in range(19, 45):
            a = ws.cell(r, 1).value
            if a is None:
                continue
            a_str = str(a).strip()
            if " - " in a_str:
                cur_route = a_str
                day_cols = []
                for c in range(2, 34):
                    v = ws.cell(r, c).value
                    if v is None:
                        continue
                    if isinstance(v, str) and "toplam" in v.lower():
                        break
                    d_idx = c - 2
                    if 0 <= d_idx < 31:
                        day_cols.append((d_idx, c))
            else:
                key = (cur_route, a_str)
                if key in daily_totals:
                    arr = daily_totals[key]
                    for d_idx, c in day_cols:
                        arr[d_idx] += _to_int(ws.cell(r, c).value)

    # 2) Sefer bazlı günlük karşılaştırma (template satırlarına göre eşle, fazla satırları aynı key'in son slotuna ekle)
    # Template'de her key'in hangi indekslerde geçtiğini bul
    key_to_slots: dict[tuple[str, str, str], list[int]] = {}
    sefer_out: list[dict[str, Any]] = []
    for idx, (row_num, hat, yon, firma) in enumerate(target_sefer_template):
        k = _norm_key(hat, yon, firma)
        key_to_slots.setdefault(k, []).append(idx)
        sefer_out.append({
            "row": row_num,
            "hat": hat,
            "yon": yon,
            "firma": firma,
            "days": [0] * 31,
        })

    for m_info in month_sheets:
        ws = src_wb[m_info["sheet_name"]]
        # R47 başlığından gün sütunlarını (D=col 4 .. 31. gün) pozisyonel çıkar
        sefer_day_cols: list[tuple[int, int]] = []
        for c in range(4, 36):
            v = ws.cell(47, c).value
            if v is None:
                continue
            if isinstance(v, str) and "toplam" in v.lower():
                break
            d_idx = c - 4
            if 0 <= d_idx < 31:
                sefer_day_cols.append((d_idx, c))

        occ_counter: dict[tuple[str, str, str], int] = {}
        for r in range(48, ws.max_row + 1):
            a = ws.cell(r, 1).value
            b = ws.cell(r, 2).value
            c_firm = ws.cell(r, 3).value
            if isinstance(a, str) and any(tok in a.upper() for tok in ("GÜNLÜK FİRMA", "AYLIK FİRMA", "GENEL KIYAS", "30 GÜNLÜK")):
                break
            if not (a and b in ("Gidiş", "Geliş") and c_firm):
                continue
            k = _norm_key(a, b, c_firm)
            slots = key_to_slots.get(k)
            if not slots:
                continue
            occ = occ_counter.get(k, 0)
            occ_counter[k] = occ + 1
            # Eğer bu ayda template'den fazla aynı (Hat, Yön, Firma) satırı varsa (örn. Şubat Çeşme-Sakız ek 2 satır),
            # son slot'a toplayarak sıfır veri kaybı sağla.
            slot_idx = slots[occ] if occ < len(slots) else slots[-1]
            target_days = sefer_out[slot_idx]["days"]
            for d_idx, col_i in sefer_day_cols:
                target_days[d_idx] += _to_int(ws.cell(r, col_i).value)

    for item in sefer_out:
        item["total"] = sum(item["days"])

    return daily_totals, sefer_out


def sync_rakip_analiz(
    source_yolcu: Path | bytes,
    target_rapor: Path | bytes,
    source_name: str = "2026 YILLIK YOLCU.xlsx",
    target_name: str = "2026 YILLIK RAPOR ANALİZİ.xlsx",
) -> tuple[bytes, dict[str, Any]]:
    """
    '2026 YILLIK RAPOR ANALİZİ.xlsx' içindeki 'Rakip Analiz' sekmesinin tüm eski sayılarını
    siler, yerine '2026 YILLIK YOLCU.xlsx' dosyasındaki 12 aylık gerçek verileri yazar.
    Diğer tüm sekmeleri birebir korur.

    Döndürür: (guncel_excel_bytes, web_panel_preview_json)
    """
    src_wb = (
        openpyxl.load_workbook(io.BytesIO(source_yolcu), data_only=True)
        if isinstance(source_yolcu, (bytes, bytearray))
        else openpyxl.load_workbook(source_yolcu, data_only=True)
    )
    tgt_wb = (
        openpyxl.load_workbook(io.BytesIO(target_rapor), data_only=False)
        if isinstance(target_rapor, (bytes, bytearray))
        else openpyxl.load_workbook(target_rapor, data_only=False)
    )

    if "Rakip Analiz" not in tgt_wb.sheetnames:
        raise ValueError("Hedef Excel dosyasında 'Rakip Analiz' sekmesi bulunamadı.")

    ws = tgt_wb["Rakip Analiz"]
    parsed_src = parse_workbook(source_yolcu, filename=source_name)
    month_sheets, _ = _detect_month_sheets(src_wb.sheetnames)

    # Eski değerleri diff için oku
    old_top_values: dict[str, int] = {}
    for block in ROUTE_BLOCKS:
        first_ws = src_wb[month_sheets[0]["sheet_name"]]
        for col_idx, _fname in _discover_block_firms(first_ws, block):
            for r in (block["gidis_row"], block["gelis_row"], block["toplam_row"]):
                coord = f"{get_column_letter(col_idx)}{r}"
                old_top_values[coord] = _to_int(ws.cell(r, col_idx).value)

    old_tilos_total = _to_int(ws["D113"].value)
    old_rakip_total = _to_int(ws["C128"].value)
    old_grand_total = old_tilos_total + old_rakip_total

    # Sefer template satırlarını (R50..R110) mevcut Rakip Analiz sayfasından oku
    sefer_template: list[tuple[int, str, str, str]] = []
    for r in range(50, 111):
        a = ws.cell(r, 1).value
        b = ws.cell(r, 2).value
        c = ws.cell(r, 3).value
        if a and b in ("Gidiş", "Geliş") and c:
            sefer_template.append((r, str(a).strip(), str(b).strip(), str(c).strip()))

    # 12 aylık kaynak günlük ve sefer verilerini hesapla
    daily_totals, sefer_rows = _extract_source_daily_and_sefer(src_wb, month_sheets, sefer_template)

    # =====================================================================
    # 1) ESKİ TÜM SAYILARI TEMİZLE (Rakip Analiz sekmesinde)
    # =====================================================================
    # Üst bloklar (R4-6, R9-11, R14-16)
    for block in ROUTE_BLOCKS:
        for c in range(block["firm_start_col"], block["firm_end_col"] + 1):
            for r in (block["gidis_row"], block["gelis_row"], block["toplam_row"]):
                ws.cell(r, c).value = None
    # Günlük firma toplamları (R22..46, B..AG)
    for r, _, _ in DAILY_SUMMARY_ROWS:
        for c in range(2, 34):
            ws.cell(r, c).value = None
    # Sefer bazlı günlük karşılaştırma (R50..110, D..AI)
    for r, _, _, _ in sefer_template:
        for c in range(4, 36):
            ws.cell(r, c).value = None
    # 12 Aylık firma toplamı (R113..122, B..D)
    for r, _ in OVERALL_FIRM_ROWS:
        for c in range(2, 5):
            ws.cell(r, c).value = None
    # Genel kıyas (R126..128, B..E)
    for r in (126, 127, 128):
        for c in range(2, 6):
            ws.cell(r, c).value = None

    # =====================================================================
    # 2) BÖLÜM 1: ÜST 5 HAT ÖZET BLOKLARINI DOLDUR (Satır 3-16)
    # =====================================================================
    ws["A1"] = f"RAKİP ANALİZ  •  {parsed_src['meta']['year']} YILLIK (12 AY TOPLAMI — GÜNCELLENDİ)"

    diffs: list[dict[str, Any]] = []
    top_blocks_preview: list[dict[str, Any]] = []
    routes_by_id = {r["id"]: r for r in parsed_src["routes"]}

    for block in ROUTE_BLOCKS:
        r_data = routes_by_id[block["id"]]
        firms_by_name = {f["name"]: f for f in r_data["firms"]}
        first_ws = src_wb[month_sheets[0]["sheet_name"]]
        block_firms_preview = []

        for col_idx, fname in _discover_block_firms(first_ws, block):
            f_obj = firms_by_name[fname]
            col_l = get_column_letter(col_idx)
            rg, rge, rt = block["gidis_row"], block["gelis_row"], block["toplam_row"]

            ws.cell(rg, col_idx).value = f_obj["gidis"]
            ws.cell(rge, col_idx).value = f_obj["gelis"]
            ws.cell(rt, col_idx).value = f"={col_l}{rg}+{col_l}{rge}"

            for rr in (rg, rge, rt):
                ws.cell(rr, col_idx).number_format = "#,##0"

            old_g = old_top_values.get(f"{col_l}{rg}", 0)
            old_ge = old_top_values.get(f"{col_l}{rge}", 0)
            old_t = old_top_values.get(f"{col_l}{rt}", 0)

            for yon_lbl, coord, ov, nv in [
                ("Gidiş", f"{col_l}{rg}", old_g, f_obj["gidis"]),
                ("Geliş", f"{col_l}{rge}", old_ge, f_obj["gelis"]),
                ("Toplam", f"{col_l}{rt}", old_t, f_obj["toplam"]),
            ]:
                if ov != nv:
                    diffs.append({
                        "section": "Üst Hat Özeti",
                        "route": block["display"],
                        "firm": fname,
                        "yon": yon_lbl,
                        "cell": coord,
                        "old": ov,
                        "new": nv,
                        "delta": nv - ov,
                    })

            block_firms_preview.append({
                "name": fname,
                "is_tilos": f_obj["is_tilos"],
                "gidis": f_obj["gidis"],
                "gelis": f_obj["gelis"],
                "toplam": f_obj["toplam"],
                "old_gidis": old_g,
                "old_gelis": old_ge,
                "old_toplam": old_t,
            })

        top_blocks_preview.append({
            "id": block["id"],
            "label": block["label"],
            "display": block["display"],
            "color": block["color"],
            "gidis": r_data["gidis"],
            "gelis": r_data["gelis"],
            "toplam": r_data["toplam"],
            "tilos_share": r_data["tilos_share"],
            "firms": block_firms_preview,
        })

    # =====================================================================
    # 3) BÖLÜM 2: GÜNLÜK FİRMA TOPLAMLARI (1..31. GÜN + TOPLAM)
    # =====================================================================
    # 31. Gün başlığını AF sütununa ekle (AE stilini kopyalayarak)
    for hr in DAILY_HEADER_ROWS:
        ws.cell(hr, 32).value = "31. Gün"
        _copy_cell_style(ws.cell(hr, 31), ws.cell(hr, 32))
        ws.cell(hr, 33).value = "Toplam"

    daily_blocks_preview: list[dict[str, Any]] = []
    grouped_daily: dict[str, list[dict[str, Any]]] = {}
    for r_idx, r_label, fname in DAILY_SUMMARY_ROWS:
        arr = daily_totals[(r_label, fname)]
        for d_idx in range(31):
            col_i = 2 + d_idx  # B=2 .. AF=32
            cell = ws.cell(r_idx, col_i)
            cell.value = arr[d_idx]
            if d_idx == 30:  # AF sütunu stili boşsa AE'den kopyala
                _copy_cell_style(ws.cell(r_idx, 31), cell)
            cell.number_format = "#,##0"
        tot_cell = ws.cell(r_idx, 33)  # AG
        tot_cell.value = f"=SUM(B{r_idx}:AF{r_idx})"
        tot_cell.number_format = "#,##0"

        grouped_daily.setdefault(r_label, []).append({
            "firm": fname,
            "is_tilos": _is_tilos(fname),
            "days": arr,
            "total": sum(arr),
        })

    for block in ROUTE_BLOCKS:
        if block["label"] in grouped_daily:
            daily_blocks_preview.append({
                "label": block["label"],
                "display": block["display"],
                "color": block["color"],
                "rows": grouped_daily[block["label"]],
            })

    # =====================================================================
    # 4) BÖLÜM 3: HAT VE FİRMA BAZINDA GÜNLÜK KARŞILAŞTIRMA (1..31. GÜN)
    # =====================================================================
    ws.cell(49, 34).value = "31. Gün"  # AH
    _copy_cell_style(ws.cell(49, 33), ws.cell(49, 34))
    ws.cell(49, 35).value = "31 Gün Toplam"  # AI

    for item in sefer_rows:
        r_idx = item["row"]
        for d_idx in range(31):
            col_i = 4 + d_idx  # D=4 .. AH=34
            cell = ws.cell(r_idx, col_i)
            cell.value = item["days"][d_idx]
            if d_idx == 30:
                _copy_cell_style(ws.cell(r_idx, 33), cell)
            cell.number_format = "#,##0"
        tot_cell = ws.cell(r_idx, 35)  # AI
        tot_cell.value = f"=SUM(D{r_idx}:AH{r_idx})"
        tot_cell.number_format = "#,##0"

    # =====================================================================
    # 5) BÖLÜM 4: 12 AYLIK FİRMA BAZINDA TOPLAM & GENEL KIYAS 2026 YILLIK
    # =====================================================================
    overall_by_name = {f["name"]: f for f in parsed_src["firms_overall"]}
    firms_summary_preview: list[dict[str, Any]] = []

    for r_idx, fname in OVERALL_FIRM_ROWS:
        f_obj = overall_by_name.get(fname, {"gidis": 0, "gelis": 0, "toplam": 0, "share": 0.0, "is_tilos": _is_tilos(fname)})
        ws.cell(r_idx, 2).value = f_obj["gidis"]
        ws.cell(r_idx, 3).value = f_obj["gelis"]
        ws.cell(r_idx, 4).value = f"=B{r_idx}+C{r_idx}"
        for c in (2, 3, 4):
            ws.cell(r_idx, c).number_format = "#,##0"
        firms_summary_preview.append({
            "name": fname,
            "is_tilos": f_obj["is_tilos"],
            "gidis": f_obj["gidis"],
            "gelis": f_obj["gelis"],
            "toplam": f_obj["toplam"],
            "share": f_obj["share"],
        })

    # Genel Kıyas 2026 Yıllık (R126 Gidiş, R127 Geliş, R128 GENEL TOPLAM)
    tilos_g = overall_by_name["Tilos Travel"]["gidis"]
    tilos_ge = overall_by_name["Tilos Travel"]["gelis"]
    rakip_g = parsed_src["meta"]["grand_gidis"] - tilos_g
    rakip_ge = parsed_src["meta"]["grand_gelis"] - tilos_ge

    ws["B126"] = "=B113"
    ws["C126"] = "=SUM(B114:B122)"
    ws["D126"] = "=B126-C126"
    ws["E126"] = "=IF((B126+C126)>0,B126/(B126+C126),0)"

    ws["B127"] = "=C113"
    ws["C127"] = "=SUM(C114:C122)"
    ws["D127"] = "=B127-C127"
    ws["E127"] = "=IF((B127+C127)>0,B127/(B127+C127),0)"

    ws["B128"] = "=B126+B127"
    ws["C128"] = "=C126+C127"
    ws["D128"] = "=B128-C128"
    ws["E128"] = "=IF((B128+C128)>0,B128/(B128+C128),0)"

    for rr in (126, 127, 128):
        for cc in (2, 3, 4):
            ws.cell(rr, cc).number_format = "#,##0"
        ws.cell(rr, 5).number_format = "0.0%"

    tilos_tot = tilos_g + tilos_ge
    rakip_tot = rakip_g + rakip_ge
    grand_tot = tilos_tot + rakip_tot

    genel_kiyas_preview = [
        {
            "yon": "Gidiş",
            "tilos": tilos_g,
            "rakip": rakip_g,
            "fark": tilos_g - rakip_g,
            "tilos_share": round(tilos_g / (tilos_g + rakip_g) * 100, 1) if (tilos_g + rakip_g) else 0.0,
        },
        {
            "yon": "Geliş",
            "tilos": tilos_ge,
            "rakip": rakip_ge,
            "fark": tilos_ge - rakip_ge,
            "tilos_share": round(tilos_ge / (tilos_ge + rakip_ge) * 100, 1) if (tilos_ge + rakip_ge) else 0.0,
        },
        {
            "yon": "GENEL TOPLAM",
            "tilos": tilos_tot,
            "rakip": rakip_tot,
            "fark": tilos_tot - rakip_tot,
            "tilos_share": round(tilos_tot / grand_tot * 100, 1) if grand_tot else 0.0,
            "is_total": True,
        },
    ]

    # Kaydet
    buf = io.BytesIO()
    tgt_wb.save(buf)

    preview = {
        "meta": {
            "source_file": source_name,
            "target_file": target_name,
            "sheet_name": "Rakip Analiz",
            "preserved_sheets": [s for s in tgt_wb.sheetnames if s != "Rakip Analiz"],
            "title": str(ws["A1"].value),
            "disclaimer": str(ws["A17"].value or ""),
            "old_tilos_total": old_tilos_total,
            "new_tilos_total": tilos_tot,
            "tilos_delta": tilos_tot - old_tilos_total,
            "old_grand_total": old_grand_total,
            "new_grand_total": grand_tot,
            "grand_delta": grand_tot - old_grand_total,
            "diff_count": len(diffs),
        },
        "diffs": diffs,
        "top_blocks": top_blocks_preview,
        "daily_blocks": daily_blocks_preview,
        "sefer_rows": sefer_rows,
        "firms_summary": firms_summary_preview,
        "genel_kiyas": genel_kiyas_preview,
    }
    return buf.getvalue(), preview
