"""Daily standalone Excel archive generator + intraday OI Diff (K) trend classifier."""
from __future__ import annotations

import datetime
import os
import re
import time

import openpyxl
from openpyxl.chart import LineChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


IST = datetime.timezone(datetime.timedelta(hours=5, minutes=30))
DATE_SHEET_RE = re.compile(r"^(\d{2}-[A-Za-z]{3}-\d{4})$")


def _num(v, default: float = 0.0) -> float:
    try:
        return float(v) if v is not None else default
    except Exception:
        return default


def classify_oi_trends(rows_out: list[dict]) -> dict:
    """Annotates each row with BULLISH / BEARISH / CHOPPY / CONSOLIDATION without lookahead."""
    n = len(rows_out)
    if n == 0:
        return {
            "current_trend": "CHOPPY / CONSOLIDATION",
            "net_window_k": 0.0,
            "bullish_pts": 0,
            "bearish_pts": 0,
            "choppy_pts": 0,
        }

    vals = [float(r.get("diff_k", 0.0)) for r in rows_out]
    days = [str(r.get("time", "")).split(" ")[0] if " " in str(r.get("time", "")) else "" for r in rows_out]

    day_spans: dict[int, tuple[int, int, float]] = {}
    i = 0
    while i < n:
        j = i
        while j < n and days[j] == days[i]:
            j += 1
        seg = vals[i:j]
        span = (max(seg) - min(seg)) if seg else 0.0
        for k in range(i, j):
            day_spans[k] = (i, j, span)
        i = j

    raw: list[str] = []
    for k in range(n):
        d_start, d_end, d_span = day_spans[k]
        d_len = d_end - d_start
        if d_len <= 1:
            raw.append("CHOPPY / CONSOLIDATION")
            continue
        w_target = 2 if (d_len <= 31 and d_span > 300) else (5 if d_len <= 85 else 7)
        s_idx = max(d_start, k - w_target)
        min_move = max(25.0, d_span * 0.10)
        if k - d_start < 2 and d_len >= 4:
            sub = vals[d_start : d_start + 4]
            net0 = sub[-1] - sub[0]
            path0 = sum(abs(sub[m] - sub[m - 1]) for m in range(1, len(sub)))
            eff0 = (abs(net0) / path0) if path0 > 0 else 0.0
            if eff0 >= 0.50 and abs(net0) >= min_move:
                raw.append("BULLISH" if net0 > 0 else "BEARISH")
            else:
                raw.append("CHOPPY / CONSOLIDATION")
            continue

        net = vals[k] - vals[s_idx]
        path = sum(abs(vals[m] - vals[m - 1]) for m in range(s_idx + 1, k + 1))
        eff = (abs(net) / path) if path > 0 else 0.0
        if eff >= 0.50 and abs(net) >= min_move:
            raw.append("BULLISH" if net > 0 else "BEARISH")
        else:
            raw.append("CHOPPY / CONSOLIDATION")

    # Smooth isolated 1-bar and 2-bar regime blips inside the same trading day
    smooth = list(raw)
    for k in range(1, n - 1):
        if days[k - 1] == days[k] == days[k + 1]:
            if smooth[k] != smooth[k - 1] and smooth[k - 1] == smooth[k + 1]:
                smooth[k] = smooth[k - 1]
    for k in range(1, n - 2):
        if days[k - 1] == days[k] == days[k + 1] == days[k + 2]:
            if smooth[k] == smooth[k + 1] and smooth[k] != smooth[k - 1] and smooth[k - 1] == smooth[k + 2]:
                smooth[k] = smooth[k - 1]
                smooth[k + 1] = smooth[k - 1]

    counts = {"BULLISH": 0, "BEARISH": 0, "CHOPPY / CONSOLIDATION": 0}
    for k, tr in enumerate(smooth):
        rows_out[k]["trend"] = tr
        rows_out[k]["trend_short"] = "CHOPPY" if tr.startswith("CHOPPY") else tr
        counts[tr] = counts.get(tr, 0) + 1

    last_start, last_end, _ = day_spans[n - 1]
    w_tail = max(last_start, (n - 1) - (5 if (last_end - last_start) <= 85 else 7))
    net_tail = round(vals[-1] - vals[w_tail], 2)
    return {
        "current_trend": smooth[-1],
        "net_window_k": net_tail,
        "bullish_pts": counts["BULLISH"],
        "bearish_pts": counts["BEARISH"],
        "choppy_pts": counts["CHOPPY / CONSOLIDATION"],
    }


def archive_filename(d_date: datetime.date, symbol: str = "NIFTY") -> str:
    return f"{symbol.upper()}_OI_{d_date.strftime('%Y-%m-%d')}.xlsx"


def _style_header(cell, bg: str = "111827", fg: str = "46F0A0") -> None:
    thin = Side(style="thin", color="334155")
    cell.fill = PatternFill("solid", fgColor=bg)
    cell.font = Font(name="Calibri", size=10, bold=True, color=fg)
    cell.alignment = Alignment(horizontal="center", vertical="center")
    cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)


def _style_cell(cell, num_fmt: str | None = None, align: str = "right", bold: bool = False, color: str = "111827") -> None:
    cell.font = Font(name="Calibri", size=10, bold=bold, color=color)
    cell.alignment = Alignment(horizontal=align, vertical="center")
    if num_fmt:
        cell.number_format = num_fmt


def save_day_workbook(rows: list[dict], d_date: datetime.date, archive_dir: str, symbol: str = "NIFTY") -> str:
    """Writes a self-contained single-day Excel file (.xlsx) with Diff(K) chart and Trend column."""
    os.makedirs(archive_dir, exist_ok=True)
    out_path = os.path.join(archive_dir, archive_filename(d_date, symbol))
    tmp_path = os.path.join(archive_dir, f".tmp_{os.getpid()}_{archive_filename(d_date, symbol)}")

    clean_rows = [dict(r) for r in rows]
    classify_oi_trends(clean_rows)

    wb = openpyxl.Workbook()
    ws = wb.active
    sh_title = d_date.strftime("%d-%b-%Y")
    ws.title = sh_title
    ws.views.sheetView[0].showGridLines = True

    ws["A1"] = "Date"
    ws["B1"] = d_date
    _style_header(ws["A1"], bg="1E293B", fg="FFFFFF")
    _style_cell(ws["B1"], "dd-mmm-yyyy", "center", bold=True)

    ws["D1"] = "Interval"
    ws["E1"] = "5 Minutes"
    _style_header(ws["D1"], bg="1E293B", fg="FFFFFF")
    _style_cell(ws["E1"], "@", "center", bold=True, color="10B981")

    ws["G1"] = "Symbol"
    ws["H1"] = symbol.upper()
    _style_header(ws["G1"], bg="1E293B", fg="FFFFFF")
    _style_cell(ws["H1"], "@", "center", bold=True, color="1D4ED8")

    headers = ["Time", "Spot", "Total CE OI", "Total PE OI", "Total Diff (PE - CE)", "Diff (K)", "PCR", "Trend", "Bias"]
    for ci, h_txt in enumerate(headers, start=1):
        _style_header(ws.cell(2, ci, h_txt))
    ws.row_dimensions[1].height = 22
    ws.row_dimensions[2].height = 23

    r_num = 3
    for pt in clean_rows:
        ce = int(round(float(pt["ce_oi"])))
        pe = int(round(float(pt["pe_oi"])))
        sp = float(pt.get("spot") or 0.0)
        tr = str(pt.get("trend") or "CHOPPY / CONSOLIDATION")
        tr_color = "059669" if "BULL" in tr else ("DC2626" if "BEAR" in tr else "D97706")

        ws.cell(r_num, 1, str(pt["time"]))
        _style_cell(ws.cell(r_num, 1), "@", "center", bold=True)
        ws.cell(r_num, 2, sp)
        _style_cell(ws.cell(r_num, 2), "#,##0.00")
        ws.cell(r_num, 3, ce)
        _style_cell(ws.cell(r_num, 3), "#,##0")
        ws.cell(r_num, 4, pe)
        _style_cell(ws.cell(r_num, 4), "#,##0")
        ws.cell(r_num, 5, f"=D{r_num}-C{r_num}")
        _style_cell(ws.cell(r_num, 5), "#,##0", bold=True, color="1D4ED8")
        ws.cell(r_num, 6, f"=(D{r_num}-C{r_num})/1000")
        _style_cell(ws.cell(r_num, 6), "#,##0.00", bold=True, color="1D4ED8")
        ws.cell(r_num, 7, f"=IF(C{r_num}>0,ROUND(D{r_num}/C{r_num},3),0)")
        _style_cell(ws.cell(r_num, 7), "0.000")
        ws.cell(r_num, 8, tr)
        _style_cell(ws.cell(r_num, 8), "@", "center", bold=True, color=tr_color)
        ws.cell(r_num, 9, f'=IF(E{r_num}>0,"BULLISH (PE>CE)",IF(E{r_num}<0,"BEARISH (CE>PE)","NEUTRAL"))')
        _style_cell(ws.cell(r_num, 9), "@", "center", bold=True)
        r_num += 1

    last_r = max(3, r_num - 1)
    widths = [11, 12, 14, 14, 21, 12, 10, 23, 18]
    for idx, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = w
    ws.freeze_panes = "A3"

    dc = LineChart()
    dc.title = f"{symbol.upper()} Diff (K) [(PE OI - CE OI) / 1000] — {sh_title}"
    dc.style = 2
    dc.varyColors = False
    dc.x_axis.delete = False
    dc.y_axis.delete = False
    dc.x_axis.tickLblPos = "low"
    dc.y_axis.tickLblPos = "nextTo"
    dc.y_axis.number_format = "#,##0.00"
    dc.width = 21
    dc.height = 12.5
    if dc.legend:
        dc.legend.position = "r"
        dc.legend.overlay = False
    dc.add_data(Reference(ws, min_col=6, max_col=6, min_row=2, max_row=last_r), titles_from_data=True)
    dc.set_categories(Reference(ws, min_col=1, min_row=3, max_row=last_r))
    if dc.series:
        dc.series[0].graphicalProperties.line.solidFill = "2563EB"
        dc.series[0].graphicalProperties.line.width = 26000
    ws.add_chart(dc, "K2")

    wb.save(tmp_path)
    wb.close()
    for attempt in range(4):
        try:
            os.replace(tmp_path, out_path)
            break
        except PermissionError:
            if attempt == 3:
                raise
            time.sleep(0.35)
    return out_path


def extract_date_rows_from_workbook(excel_path: str, d_date: datetime.date) -> list[dict]:
    if not excel_path or not os.path.exists(excel_path):
        return []
    sh_name = d_date.strftime("%d-%b-%Y")
    wb = openpyxl.load_workbook(excel_path, read_only=True, data_only=True)
    rows: list[dict] = []
    try:
        if sh_name not in wb.sheetnames:
            return []
        ws = wb[sh_name]
        for idx, r in enumerate(ws.iter_rows(values_only=True), start=1):
            if idx <= 2 or not r or r[1] is None or r[2] is None or r[3] is None:
                continue
            ce = int(round(_num(r[2])))
            pe = int(round(_num(r[3])))
            tot_diff = pe - ce
            rows.append({
                "time": str(r[1]),
                "spot": round(_num(r[6]), 2) if len(r) > 6 else 0.0,
                "ce_oi": ce,
                "pe_oi": pe,
                "total_diff": tot_diff,
                "diff_k": round(tot_diff / 1000.0, 2),
                "pcr": round(pe / ce, 3) if ce > 0 else 0.0,
                "bias": "BULLISH (PE>CE)" if tot_diff > 0 else ("BEARISH (CE>PE)" if tot_diff < 0 else "NEUTRAL"),
            })
    finally:
        wb.close()
    return rows


def sync_archive_from_monthly(
    excel_path: str,
    archive_dir: str,
    target_date: datetime.date | None = None,
    symbol: str = "NIFTY",
) -> list[str]:
    """Exports one date (target_date) or all historical date tabs from monthly workbook to daily_archive/."""
    if not excel_path or not os.path.exists(excel_path):
        return []
    wb = openpyxl.load_workbook(excel_path, read_only=True, data_only=True)
    sheets_to_export: list[datetime.date] = []
    try:
        for name in wb.sheetnames:
            if not DATE_SHEET_RE.match(name):
                continue
            try:
                d_obj = datetime.datetime.strptime(name, "%d-%b-%Y").date()
            except Exception:
                continue
            if target_date is None or d_obj == target_date:
                sheets_to_export.append(d_obj)
    finally:
        wb.close()

    saved_paths: list[str] = []
    for d_obj in sorted(sheets_to_export):
        day_rows = extract_date_rows_from_workbook(excel_path, d_obj)
        if day_rows or d_obj == target_date:
            saved_paths.append(save_day_workbook(day_rows, d_obj, archive_dir, symbol=symbol))
    return saved_paths


def list_archives(archive_dir: str) -> list[dict]:
    """Lists saved daily Excel archives sorted newest date first."""
    if not os.path.exists(archive_dir):
        return []
    items = []
    for fname in os.listdir(archive_dir):
        if fname.startswith(".") or fname.startswith("~$") or not fname.lower().endswith(".xlsx"):
            continue
        m = re.search(r"(\d{4}-\d{2}-\d{2})", fname)
        if not m:
            continue
        iso = m.group(1)
        try:
            d_obj = datetime.datetime.strptime(iso, "%Y-%m-%d").date()
            d_str = d_obj.strftime("%d-%b-%Y")
        except Exception:
            d_str = iso
        full = os.path.join(archive_dir, fname)
        try:
            sz_kb = round(os.path.getsize(full) / 1024.0, 1)
        except Exception:
            sz_kb = 0.0
        items.append({
            "filename": fname,
            "date_iso": iso,
            "date_str": d_str,
            "size_kb": sz_kb,
        })
    items.sort(key=lambda x: x["date_iso"], reverse=True)
    return items
