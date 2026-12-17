"""
Tilos Travel — Yıllık Yolcu Raporu Analiz & Excel Export Motoru
"""
from __future__ import annotations

import io
import re
from copy import copy
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# Türkçe ay sıralaması ve normalizasyon eşlemesi
MONTH_ORDER = [
    ("OCAK", "Ocak"),
    ("SUBAT", "Şubat"),
    ("MART", "Mart"),
    ("NISAN", "Nisan"),
    ("MAYIS", "Mayıs"),
    ("HAZIRAN", "Haziran"),
    ("TEMMUZ", "Temmuz"),
    ("AGUSTOS", "Ağustos"),
    ("EYLUL", "Eylül"),
    ("EKIM", "Ekim"),
    ("KASIM", "Kasım"),
    ("ARALIK", "Aralık"),
]

# Üst özet tablo blok tanımları (Rapor şablonuyla birebir uyumlu)
ROUTE_BLOCKS = [
    {
        "id": "fethiye-rodos",
        "label": "FETHİYE - RODOS",
        "display": "Fethiye – Rodos",
        "header_row": 3,
        "label_col": 1,
        "yon_col": 2,
        "gidis_row": 4,
        "gelis_row": 5,
        "toplam_row": 6,
        "firm_start_col": 3,
        "firm_end_col": 4,
        "color": "#0EA5E9",
    },
    {
        "id": "kusadasi-samos",
        "label": "KUŞADASI - SAMOS",
        "display": "Kuşadası – Samos",
        "header_row": 3,
        "label_col": 6,
        "yon_col": 7,
        "gidis_row": 4,
        "gelis_row": 5,
        "toplam_row": 6,
        "firm_start_col": 8,
        "firm_end_col": 12,
        "color": "#8B5CF6",
    },
    {
        "id": "bodrum-kos",
        "label": "BODRUM - KOS",
        "display": "Bodrum – Kos",
        "header_row": 8,
        "label_col": 1,
        "yon_col": 2,
        "gidis_row": 9,
        "gelis_row": 10,
        "toplam_row": 11,
        "firm_start_col": 3,
        "firm_end_col": 9,
        "color": "#06B6D4",
    },
    {
        "id": "cesme-sakiz",
        "label": "ÇEŞME - SAKIZ",
        "display": "Çeşme – Sakız",
        "header_row": 8,
        "label_col": 11,
        "yon_col": 12,
        "gidis_row": 9,
        "gelis_row": 10,
        "toplam_row": 11,
        "firm_start_col": 13,
        "firm_end_col": 13,
        "color": "#F59E0B",
    },
    {
        "id": "bodrum-leros",
        "label": "BODRUM - LEROS",
        "display": "Bodrum – Leros",
        "header_row": 13,
        "label_col": 1,
        "yon_col": 2,
        "gidis_row": 14,
        "gelis_row": 15,
        "toplam_row": 16,
        "firm_start_col": 3,
        "firm_end_col": 4,
        "color": "#10B981",
    },
]


def _normalize_tr(text: str) -> str:
    """Türkçe karakterleri sadeleştirerek büyük harfe çevirir."""
    mapping = str.maketrans({
        "İ": "I", "I": "I", "ı": "I", "i": "I",
        "Ş": "S", "ş": "S",
        "Ğ": "G", "ğ": "G",
        "Ü": "U", "ü": "U",
        "Ö": "O", "ö": "O",
        "Ç": "C", "ç": "C",
    })
    return re.sub(r"\s+", " ", str(text or "").strip().translate(mapping).upper())


def _is_tilos(firm_name: str) -> bool:
    return "tilos" in str(firm_name or "").lower()


def _to_int(val: Any) -> int:
    if val is None or val == "":
        return 0
    try:
        return int(round(float(val)))
    except (TypeError, ValueError):
        return 0


def _detect_month_sheets(sheetnames: list[str]) -> tuple[list[dict[str, str]], list[dict[str, str]]]:
    """Çalışma kitabındaki ay sayfalarını sırasıyla bulur ve isim anormalliklerini not eder."""
    month_lookup = {key: (idx, display) for idx, (key, display) in enumerate(MONTH_ORDER)}
    found: list[tuple[int, dict[str, str]]] = []
    notes: list[dict[str, str]] = []

    for raw_name in sheetnames:
        norm = _normalize_tr(raw_name)
        if norm in month_lookup:
            idx, display = month_lookup[norm]
            found.append((idx, {"sheet_name": raw_name, "key": norm, "display": display, "index": idx + 1}))
            if raw_name != raw_name.strip():
                notes.append({
                    "severity": "info",
                    "title": f"Sayfa Adında Gizli Boşluk: '{raw_name}'",
                    "detail": (
                        f"Excel'de '{raw_name}' sayfa adının kenarında boşluk karakteri tespit edildi. "
                        "Sistem bunu otomatik normalize ederek hatasız okudu."
                    ),
                })

    found.sort(key=lambda x: x[0])
    return [item for _, item in found], notes


def _detect_year(wb: openpyxl.Workbook, filename: str) -> str:
    for s in wb.sheetnames:
        val = str(wb[s]["A1"].value or "")
        m = re.search(r"(20\d{2})", val)
        if m:
            return m.group(1)
    m = re.search(r"(20\d{2})", filename)
    return m.group(1) if m else "2026"


def _discover_block_firms(ws: openpyxl.worksheet.worksheet.Worksheet, block: dict[str, Any]) -> list[tuple[int, str]]:
    """Verilen hat bloğundaki firma sütunlarını dinamik olarak okur."""
    firms: list[tuple[int, str]] = []
    c = block["firm_start_col"]
    max_scan = max(block["firm_end_col"], c + 12)
    while c <= max_scan:
        val = ws.cell(block["header_row"], c).value
        if val is None or str(val).strip() == "":
            if c > block["firm_end_col"]:
                break
            c += 1
            continue
        text = str(val).strip()
        # Eğer sağdaki başka bir hat bloğunun başlığına denk geldiyse dur
        if _normalize_tr(text) in {"FETHIYE - RODOS", "KUSADASI - SAMOS", "BODRUM - KOS", "CESME - SAKIZ", "BODRUM - LEROS", "YON"}:
            break
        firms.append((c, text))
        c += 1
    return firms


def parse_workbook(source: Path | bytes, filename: str = "2026 YILLIK YOLCU.xlsx") -> dict[str, Any]:
    """Excel çalışma kitabını analiz eder ve web paneli için kapsamlı JSON verisi döndürür."""
    if isinstance(source, (bytes, bytearray)):
        wb = openpyxl.load_workbook(io.BytesIO(source), data_only=True)
    else:
        wb = openpyxl.load_workbook(source, data_only=True)
        filename = source.name

    month_sheets, audit_notes = _detect_month_sheets(wb.sheetnames)
    if not month_sheets:
        raise ValueError("Excel dosyasında ay sayfaları (OCAK–ARALIK) bulunamadı.")

    year = _detect_year(wb, filename)

    # TABLO sayfası durum kontrolü
    if "TABLO" in wb.sheetnames:
        ws_tablo = wb["TABLO"]
        tablo_title = str(ws_tablo["A1"].value or "")
        empty_summary = all(
            ws_tablo.cell(b["toplam_row"], b["firm_start_col"]).value in (None, "")
            for b in ROUTE_BLOCKS
        )
        if empty_summary:
            audit_notes.append({
                "severity": "info",
                "title": "TABLO Sayfası Boş Şablon Durumunda",
                "detail": (
                    f"Kaynak dosyadaki 'TABLO' sayfasının üst hat özetleri boş (Başlık: '{tablo_title}'). "
                    "Sağ üstteki 'TABLO Doldurulmuş Excel İndir' butonuyla 12 aylık formüllü çıktıyı hemen indirebilirsiniz."
                ),
            })

    # Hat ve firma yapılarını ilk ay sayfasından başlat
    first_ws = wb[month_sheets[0]["sheet_name"]]
    route_firms_map: dict[str, list[tuple[int, str]]] = {}
    for block in ROUTE_BLOCKS:
        route_firms_map[block["id"]] = _discover_block_firms(first_ws, block)

    # Toplam biriktiriciler
    routes_data: dict[str, dict[str, Any]] = {}
    for block in ROUTE_BLOCKS:
        firms_dict = {}
        for col_idx, fname in route_firms_map[block["id"]]:
            firms_dict[fname] = {
                "name": fname,
                "col": col_idx,
                "is_tilos": _is_tilos(fname),
                "gidis": 0,
                "gelis": 0,
                "toplam": 0,
                "monthly": [],
            }
        routes_data[block["id"]] = {
            "id": block["id"],
            "label": block["label"],
            "display": block["display"],
            "color": block["color"],
            "gidis": 0,
            "gelis": 0,
            "toplam": 0,
            "tilos_gidis": 0,
            "tilos_gelis": 0,
            "tilos_toplam": 0,
            "rakip_gidis": 0,
            "rakip_gelis": 0,
            "rakip_toplam": 0,
            "firms": firms_dict,
            "monthly": [],
        }

    monthly_totals: list[dict[str, Any]] = []
    firms_overall: dict[str, dict[str, Any]] = {}

    for m_info in month_sheets:
        ws = wb[m_info["sheet_name"]]
        m_gidis = 0
        m_gelis = 0
        m_toplam = 0
        m_tilos = 0
        m_rakip = 0
        m_by_route: dict[str, dict[str, int]] = {}
        top_by_firm_month: dict[str, list[int]] = {}

        for block in ROUTE_BLOCKS:
            rid = block["id"]
            r_obj = routes_data[rid]
            r_m_gidis = 0
            r_m_gelis = 0
            r_m_toplam = 0
            r_m_tilos = 0
            r_m_rakip = 0

            for col_idx, fname in route_firms_map[rid]:
                gid = _to_int(ws.cell(block["gidis_row"], col_idx).value)
                gel = _to_int(ws.cell(block["gelis_row"], col_idx).value)
                top = _to_int(ws.cell(block["toplam_row"], col_idx).value)
                if top == 0 and (gid + gel) > 0:
                    top = gid + gel
                elif gid + gel != top:
                    audit_notes.append({
                        "severity": "warning",
                        "title": f"Toplam Uyuşmazlığı ({m_info['display']} • {block['display']})",
                        "detail": f"{fname}: Gidiş ({gid:,}) + Geliş ({gel:,}) != Toplam ({top:,}).",
                    })

                f_obj = r_obj["firms"][fname]
                f_obj["gidis"] += gid
                f_obj["gelis"] += gel
                f_obj["toplam"] += top
                f_obj["monthly"].append({
                    "month": m_info["display"],
                    "gidis": gid,
                    "gelis": gel,
                    "toplam": top,
                })

                r_m_gidis += gid
                r_m_gelis += gel
                r_m_toplam += top
                if _is_tilos(fname):
                    r_m_tilos += top
                    r_obj["tilos_gidis"] += gid
                    r_obj["tilos_gelis"] += gel
                    r_obj["tilos_toplam"] += top
                else:
                    r_m_rakip += top
                    r_obj["rakip_gidis"] += gid
                    r_obj["rakip_gelis"] += gel
                    r_obj["rakip_toplam"] += top

                top_by_firm_month.setdefault(fname, [0, 0])
                top_by_firm_month[fname][0] += gid
                top_by_firm_month[fname][1] += gel

                ov = firms_overall.setdefault(fname, {
                    "name": fname,
                    "is_tilos": _is_tilos(fname),
                    "gidis": 0,
                    "gelis": 0,
                    "toplam": 0,
                    "routes": set(),
                })
                ov["gidis"] += gid
                ov["gelis"] += gel
                ov["toplam"] += top
                if top > 0:
                    ov["routes"].add(block["display"])

            r_obj["gidis"] += r_m_gidis
            r_obj["gelis"] += r_m_gelis
            r_obj["toplam"] += r_m_toplam
            r_obj["monthly"].append({
                "month": m_info["display"],
                "gidis": r_m_gidis,
                "gelis": r_m_gelis,
                "toplam": r_m_toplam,
                "tilos": r_m_tilos,
                "rakip": r_m_rakip,
                "tilos_share": round((r_m_tilos / r_m_toplam * 100), 1) if r_m_toplam else 0.0,
            })

            m_by_route[rid] = {
                "gidis": r_m_gidis,
                "gelis": r_m_gelis,
                "toplam": r_m_toplam,
                "tilos": r_m_tilos,
                "rakip": r_m_rakip,
            }
            m_gidis += r_m_gidis
            m_gelis += r_m_gelis
            m_toplam += r_m_toplam
            m_tilos += r_m_tilos
            m_rakip += r_m_rakip

        # Alt "Firma Bazında Toplam" ile çapraz kontrol
        bot_by_firm: dict[str, list[int]] = {}
        for r in range(17, ws.max_row + 1):
            if ws.cell(r, 1).value == "Firma" and ws.cell(r, 2).value == "Gidiş Toplam":
                rr = r + 1
                while rr <= ws.max_row and ws.cell(rr, 1).value:
                    fn = str(ws.cell(rr, 1).value).strip()
                    bot_by_firm[fn] = [_to_int(ws.cell(rr, 2).value), _to_int(ws.cell(rr, 3).value)]
                    rr += 1
                break

        if bot_by_firm:
            for fn in sorted(set(top_by_firm_month) | set(bot_by_firm)):
                t_val = top_by_firm_month.get(fn, [0, 0])
                b_val = bot_by_firm.get(fn, [0, 0])
                if t_val != b_val:
                    diff = (b_val[0] + b_val[1]) - (t_val[0] + t_val[1])
                    # Varsa Excel içi "Dikkat:" notunu da ekle
                    extra_note = ""
                    for rr in range(max(1, ws.max_row - 8), ws.max_row + 1):
                        v = str(ws.cell(rr, 1).value or "")
                        if v.lower().startswith("dikkat"):
                            extra_note = f" (Excel notu: {v})"
                            break
                    audit_notes.append({
                        "severity": "warning",
                        "title": f"Üst/Alt Toplam Farkı: {m_info['display']} • {fn} ({diff:+d} yolcu)",
                        "detail": (
                            f"Üst hat özetlerinde {fn} toplamı {t_val[0]+t_val[1]:,} iken "
                            f"alt firma toplamı tablosunda {b_val[0]+b_val[1]:,} görünüyor.{extra_note}"
                        ),
                    })

        monthly_totals.append({
            "month": m_info["display"],
            "sheet_name": m_info["sheet_name"],
            "gidis": m_gidis,
            "gelis": m_gelis,
            "toplam": m_toplam,
            "tilos": m_tilos,
            "rakip": m_rakip,
            "tilos_share": round((m_tilos / m_toplam * 100), 1) if m_toplam else 0.0,
            "by_route": m_by_route,
        })

    # Son hesaplamalar ve pay oranları
    grand_gidis = sum(r["gidis"] for r in routes_data.values())
    grand_gelis = sum(r["gelis"] for r in routes_data.values())
    grand_toplam = sum(r["toplam"] for r in routes_data.values())
    grand_tilos = sum(r["tilos_toplam"] for r in routes_data.values())
    grand_rakip = sum(r["rakip_toplam"] for r in routes_data.values())

    routes_list: list[dict[str, Any]] = []
    for block in ROUTE_BLOCKS:
        r = routes_data[block["id"]]
        r["tilos_share"] = round((r["tilos_toplam"] / r["toplam"] * 100), 1) if r["toplam"] else 0.0
        r["overall_share"] = round((r["toplam"] / grand_toplam * 100), 1) if grand_toplam else 0.0
        firms_arr = []
        for f in r["firms"].values():
            f["share"] = round((f["toplam"] / r["toplam"] * 100), 1) if r["toplam"] else 0.0
            firms_arr.append(f)
        # Tilos ilk sırada, diğerleri toplama göre azalan
        firms_arr.sort(key=lambda x: (0 if x["is_tilos"] else 1, -x["toplam"]))
        r["firms"] = firms_arr
        routes_list.append(r)

    firms_overall_list = []
    for f in firms_overall.values():
        firms_overall_list.append({
            "name": f["name"],
            "is_tilos": f["is_tilos"],
            "gidis": f["gidis"],
            "gelis": f["gelis"],
            "toplam": f["toplam"],
            "share": round((f["toplam"] / grand_toplam * 100), 1) if grand_toplam else 0.0,
            "routes": sorted(f["routes"]),
        })
    firms_overall_list.sort(key=lambda x: (0 if x["is_tilos"] else 1, -x["toplam"]))

    peak_month = max(monthly_totals, key=lambda x: x["toplam"]) if monthly_totals else None
    top_route = max(routes_list, key=lambda x: x["toplam"]) if routes_list else None

    return {
        "meta": {
            "filename": filename,
            "year": year,
            "month_count": len(month_sheets),
            "months": [m["display"] for m in month_sheets],
            "grand_gidis": grand_gidis,
            "grand_gelis": grand_gelis,
            "grand_toplam": grand_toplam,
            "grand_tilos": grand_tilos,
            "grand_rakip": grand_rakip,
            "grand_tilos_share": round((grand_tilos / grand_toplam * 100), 1) if grand_toplam else 0.0,
            "peak_month": peak_month["month"] if peak_month else "-",
            "peak_month_total": peak_month["toplam"] if peak_month else 0,
            "top_route": top_route["display"] if top_route else "-",
            "top_route_total": top_route["toplam"] if top_route else 0,
            "top_route_share": top_route["overall_share"] if top_route else 0.0,
        },
        "routes": routes_list,
        "monthly_totals": monthly_totals,
        "firms_overall": firms_overall_list,
        "audit_notes": audit_notes,
    }


def build_filled_excel(source: Path | bytes, filename: str = "2026 YILLIK YOLCU.xlsx") -> bytes:
    """
    Orijinal Excel dosyasının TABLO sayfasını 12 aylık dinamik Excel formülleriyle doldurur,
    altına 12 Aylık × Hat Özet Matrisi ve Yıllık Firma/Genel Kıyas tablolarını ekler.
    """
    if isinstance(source, (bytes, bytearray)):
        wb = openpyxl.load_workbook(io.BytesIO(source), data_only=False)
    else:
        wb = openpyxl.load_workbook(source, data_only=False)
        filename = source.name

    parsed = parse_workbook(source, filename)
    month_sheets, _ = _detect_month_sheets(wb.sheetnames)
    year = parsed["meta"]["year"]

    if "TABLO" in wb.sheetnames:
        ws = wb["TABLO"]
    else:
        ws = wb.create_sheet("TABLO", 0)

    # 1. Başlık güncelle
    ws["A1"] = f"RAKİP ANALİZ  •  {year} YILLIK TOPLAM ({len(month_sheets)} AY)"

    # 2. Üst 5 hat bloğuna 12 aylık dinamik SUM formüllerini yaz
    first_month_ws = wb[month_sheets[0]["sheet_name"]]
    sheet_refs = [f"'{m['sheet_name']}'" for m in month_sheets]

    for block in ROUTE_BLOCKS:
        firms = _discover_block_firms(first_month_ws, block)
        for col_idx, _fname in firms:
            col_l = get_column_letter(col_idx)
            r_gid = block["gidis_row"]
            r_gel = block["gelis_row"]
            r_top = block["toplam_row"]

            ws.cell(r_gid, col_idx).value = "=" + "+".join(f"{sr}!{col_l}{r_gid}" for sr in sheet_refs)
            ws.cell(r_gel, col_idx).value = "=" + "+".join(f"{sr}!{col_l}{r_gel}" for sr in sheet_refs)
            ws.cell(r_top, col_idx).value = f"={col_l}{r_gid}+{col_l}{r_gel}"

            for rr in (r_gid, r_gel, r_top):
                ws.cell(rr, col_idx).number_format = "#,##0"
            ws.cell(r_top, col_idx).font = Font(name="Calibri", size=10, bold=True)

    # 3. Satır 17 ve altındaki Ağustos kopyasını temizle
    for mr in list(ws.merged_cells.ranges):
        if mr.min_row >= 17:
            ws.unmerge_cells(str(mr))
    if ws.max_row >= 17:
        ws.delete_rows(17, ws.max_row - 16)

    # Ortak stiller
    navy_fill = PatternFill("solid", fgColor="1F4E78")
    sub_fill = PatternFill("solid", fgColor="D9E1F2")
    zebra_fill = PatternFill("solid", fgColor="F5F8FC")
    total_fill = PatternFill("solid", fgColor="E2EFDA")
    tilos_fill = PatternFill("solid", fgColor="E8F4FD")

    title_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    hdr_font = Font(name="Calibri", size=10, bold=True, color="1F4E78")
    body_font = Font(name="Calibri", size=10, color="1E293B")
    bold_font = Font(name="Calibri", size=10, bold=True, color="0F172A")
    thin_side = Side(style="thin", color="CBD5E1")
    border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    # 4. HAT BAZINDA YILLIK ÖZET TABLOSU (Satır 18)
    row = 18
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=8)
    c = ws.cell(row, 1, f"{year} YILLIK HAT BAZINDA TOPLAM ÖZETİ (TİLOS VS RAKİPLER)")
    c.font = title_font
    c.fill = navy_fill
    c.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[row].height = 24

    row += 1
    headers = ["Hat", "Gidiş", "Geliş", "Hat Toplamı", "Tilos Travel", "Rakipler", "Tilos Payı %", "Genel Pay %"]
    for idx, h in enumerate(headers, start=1):
        cell = ws.cell(row, idx, h)
        cell.font = hdr_font
        cell.fill = sub_fill
        cell.alignment = Alignment(horizontal="center" if idx > 1 else "left", vertical="center")
        cell.border = border
    ws.row_dimensions[row].height = 20

    route_start_row = row + 1
    for i, r_data in enumerate(parsed["routes"]):
        row += 1
        vals = [
            r_data["display"],
            r_data["gidis"],
            r_data["gelis"],
            r_data["toplam"],
            r_data["tilos_toplam"],
            r_data["rakip_toplam"],
            r_data["tilos_share"] / 100.0,
            r_data["overall_share"] / 100.0,
        ]
        for idx, v in enumerate(vals, start=1):
            cell = ws.cell(row, idx, v)
            cell.font = bold_font if idx in (1, 4) else body_font
            cell.border = border
            if i % 2 == 1:
                cell.fill = zebra_fill
            if idx == 1:
                cell.alignment = Alignment(horizontal="left", vertical="center")
            elif idx in (7, 8):
                cell.number_format = "0.0%"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            else:
                cell.number_format = "#,##0"
                cell.alignment = Alignment(horizontal="right", vertical="center")

    route_end_row = row
    row += 1
    ws.cell(row, 1, "GENEL TOPLAM").font = bold_font
    ws.cell(row, 2, f"=SUM(B{route_start_row}:B{route_end_row})")
    ws.cell(row, 3, f"=SUM(C{route_start_row}:C{route_end_row})")
    ws.cell(row, 4, f"=SUM(D{route_start_row}:D{route_end_row})")
    ws.cell(row, 5, f"=SUM(E{route_start_row}:E{route_end_row})")
    ws.cell(row, 6, f"=SUM(F{route_start_row}:F{route_end_row})")
    ws.cell(row, 7, f"=IF(D{row}>0,E{row}/D{row},0)")
    ws.cell(row, 8, 1.0)
    for idx in range(1, 9):
        cell = ws.cell(row, idx)
        cell.font = bold_font
        cell.fill = total_fill
        cell.border = border
        if idx in (7, 8):
            cell.number_format = "0.0%"
            cell.alignment = Alignment(horizontal="right", vertical="center")
        elif idx > 1:
            cell.number_format = "#,##0"
            cell.alignment = Alignment(horizontal="right", vertical="center")

    # 5. 12 AYLIK × HAT ÖZET MATRİSİ
    row += 2
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=9)
    c = ws.cell(row, 1, f"{year} AYLIK HAT KIRILIMI (12 AY)")
    c.font = title_font
    c.fill = navy_fill
    c.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[row].height = 24

    row += 1
    m_headers = [
        "Ay",
        "Fethiye–Rodos",
        "Kuşadası–Samos",
        "Bodrum–Kos",
        "Çeşme–Sakız",
        "Bodrum–Leros",
        "Ay Toplamı",
        "Tilos Travel",
        "Tilos Payı %",
    ]
    for idx, h in enumerate(m_headers, start=1):
        cell = ws.cell(row, idx, h)
        cell.font = hdr_font
        cell.fill = sub_fill
        cell.alignment = Alignment(horizontal="center" if idx > 1 else "left", vertical="center")
        cell.border = border

    m_start = row + 1
    for i, m in enumerate(parsed["monthly_totals"]):
        row += 1
        br = m["by_route"]
        vals = [
            m["month"],
            br["fethiye-rodos"]["toplam"],
            br["kusadasi-samos"]["toplam"],
            br["bodrum-kos"]["toplam"],
            br["cesme-sakiz"]["toplam"],
            br["bodrum-leros"]["toplam"],
            f"=SUM(B{row}:F{row})",
            m["tilos"],
            f"=IF(G{row}>0,H{row}/G{row},0)",
        ]
        for idx, v in enumerate(vals, start=1):
            cell = ws.cell(row, idx, v)
            cell.font = bold_font if idx in (1, 7) else body_font
            cell.border = border
            if i % 2 == 1:
                cell.fill = zebra_fill
            if idx == 9:
                cell.number_format = "0.0%"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif idx > 1:
                cell.number_format = "#,##0"
                cell.alignment = Alignment(horizontal="right", vertical="center")

    m_end = row
    row += 1
    ws.cell(row, 1, "YILLIK TOPLAM")
    for idx in range(2, 9):
        col_l = get_column_letter(idx)
        ws.cell(row, idx, f"=SUM({col_l}{m_start}:{col_l}{m_end})")
    ws.cell(row, 9, f"=IF(G{row}>0,H{row}/G{row},0)")
    for idx in range(1, 10):
        cell = ws.cell(row, idx)
        cell.font = bold_font
        cell.fill = total_fill
        cell.border = border
        if idx == 9:
            cell.number_format = "0.0%"
            cell.alignment = Alignment(horizontal="right", vertical="center")
        elif idx > 1:
            cell.number_format = "#,##0"
            cell.alignment = Alignment(horizontal="right", vertical="center")

    # 6. FİRMA BAZINDA YILLIK TOPLAM
    row += 2
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=5)
    c = ws.cell(row, 1, f"{year} YILLIK FİRMA BAZINDA TOPLAM (TÜM HATLAR)")
    c.font = title_font
    c.fill = navy_fill
    c.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[row].height = 24

    row += 1
    for idx, h in enumerate(["Firma", "Gidiş", "Geliş", "Toplam", "Pazar Payı %"], start=1):
        cell = ws.cell(row, idx, h)
        cell.font = hdr_font
        cell.fill = sub_fill
        cell.alignment = Alignment(horizontal="center" if idx > 1 else "left", vertical="center")
        cell.border = border

    f_start = row + 1
    for i, f in enumerate(parsed["firms_overall"]):
        row += 1
        vals = [f["name"], f["gidis"], f["gelis"], f["toplam"], f["share"] / 100.0]
        for idx, v in enumerate(vals, start=1):
            cell = ws.cell(row, idx, v)
            cell.font = bold_font if f["is_tilos"] else body_font
            cell.border = border
            if f["is_tilos"]:
                cell.fill = tilos_fill
            elif i % 2 == 1:
                cell.fill = zebra_fill
            if idx == 5:
                cell.number_format = "0.0%"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif idx > 1:
                cell.number_format = "#,##0"
                cell.alignment = Alignment(horizontal="right", vertical="center")

    # Sütun genişliklerini okunaklı hale getir
    col_widths = {1: 22, 2: 15, 3: 16, 4: 16, 5: 16, 6: 18, 7: 15, 8: 15, 9: 15, 10: 14, 11: 18, 12: 14, 13: 15}
    for col_i, w in col_widths.items():
        cur = ws.column_dimensions[get_column_letter(col_i)].width or 0
        ws.column_dimensions[get_column_letter(col_i)].width = max(cur, w)

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()
