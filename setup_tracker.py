"""Build monthly OI_Tracker_YYYY_MM.xlsx with Live_OI (1 Total OI Diff chart), Daily_Summary & separate sheet per date."""
from __future__ import annotations

import datetime
import os
import sys

os.environ.setdefault("OPENBLAS_NUM_THREADS", "1")
os.environ.setdefault("OMP_NUM_THREADS", "1")
os.environ.setdefault("MKL_NUM_THREADS", "1")

import openpyxl
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo
import pyxlsb
import requests
import truststore

truststore.inject_into_ssl()

HERE = os.path.dirname(os.path.abspath(__file__))
XLSB_DEFAULT = r"C:\Users\omsan\.gemini\antigravity\brain\a53ed11f-fc00-4df0-9615-81adb07bf77d\.user_uploaded\media_1797429989930_26dd8854.xlsb"

IST = datetime.timezone(datetime.timedelta(hours=5, minutes=30))
NSE_HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36",
    "Accept": "*/*",
    "Accept-Language": "en-US,en;q=0.9",
    "Referer": "https://www.nseindia.com/option-chain",
}


def monthly_workbook_path(base_dir: str = HERE, dt: datetime.date | datetime.datetime | None = None) -> str:
    d = dt or datetime.datetime.now(IST)
    return os.path.join(base_dir, f"OI_Tracker_{d.strftime('%Y_%m')}.xlsx")


def excel_serial_to_date(serial: float) -> datetime.date:
    return datetime.date(1899, 12, 30) + datetime.timedelta(days=int(round(serial)))


def excel_time_to_str(frac: float) -> str:
    mins = int(round((float(frac) % 1.0) * 1440))
    hh, mm = divmod(mins, 60)
    return f"{hh:02d}:{mm:02d}"


def fetch_yahoo_nifty_15m() -> dict[tuple[str, str], float]:
    try:
        r = requests.get(
            "https://query1.finance.yahoo.com/v8/finance/chart/%5ENSEI?range=10d&interval=15m",
            headers={"User-Agent": "Mozilla/5.0"},
            timeout=12,
        )
        r.raise_for_status()
        res = r.json()["chart"]["result"][0]
        ts = res["timestamp"]
        cl = res["indicators"]["quote"][0]["close"]
        out: dict[tuple[str, str], float] = {}
        for t, c in zip(ts, cl):
            if c is None:
                continue
            dt = datetime.datetime.fromtimestamp(t, IST)
            out[(dt.strftime("%Y-%m-%d"), dt.strftime("%H:%M"))] = round(float(c), 2)
        return out
    except Exception as e:
        print(f"[WARN] Yahoo spot fetch failed: {e}")
        return {}


def fetch_live_nse_snapshot(symbol: str = "NIFTY") -> dict | None:
    try:
        s = requests.Session()
        s.get("https://www.nseindia.com/option-chain", headers=NSE_HEADERS, timeout=12)
        info = s.get(
            f"https://www.nseindia.com/api/option-chain-contract-info?symbol={symbol}",
            headers=NSE_HEADERS,
            timeout=12,
        )
        info.raise_for_status()
        exp = info.json()["expiryDates"][0]
        oc = s.get(
            f"https://www.nseindia.com/api/option-chain-v3?type=Indices&symbol={symbol}&expiry={exp}",
            headers=NSE_HEADERS,
            timeout=12,
        )
        oc.raise_for_status()
        d = oc.json()
        recs = d["records"]
        spot = float(recs["underlyingValue"])
        ts_raw = recs.get("timestamp", "")
        tot_ce = sum(int(x["CE"].get("openInterest") or 0) for x in recs["data"] if "CE" in x)
        tot_pe = sum(int(x["PE"].get("openInterest") or 0) for x in recs["data"] if "PE" in x)
        chg_ce = sum(int(x["CE"].get("changeinOpenInterest") or 0) for x in recs["data"] if "CE" in x)
        chg_pe = sum(int(x["PE"].get("changeinOpenInterest") or 0) for x in recs["data"] if "PE" in x)
        return {
            "timestamp_str": ts_raw,
            "expiry": exp,
            "spot": spot,
            "ce_oi": tot_ce,
            "pe_oi": tot_pe,
            "ce_chg": chg_ce,
            "pe_chg": chg_pe,
        }
    except Exception as e:
        print(f"[WARN] Live NSE fetch failed: {e}")
        return None


def parse_daily_xlsb(xlsb_path: str) -> dict:
    days: dict[str, dict] = {}
    lot_rows = []
    if not os.path.exists(xlsb_path):
        return {"days": days, "lot_rows": lot_rows}

    with pyxlsb.open_workbook(xlsb_path) as wb:
        for sh_name in wb.sheets:
            with wb.get_sheet(sh_name) as sh:
                raw_rows = [[c.v for c in row] for row in sh.rows()]
                if not raw_rows:
                    continue
                if sh_name in ("Sheet1", "Sheet2", "Sheet3"):
                    date_val = raw_rows[0][1] if len(raw_rows[0]) > 1 else None
                    if not isinstance(date_val, (int, float)):
                        continue
                    dt = excel_serial_to_date(date_val)
                    d_iso = dt.strftime("%Y-%m-%d")
                    points = []
                    for r in raw_rows[2:]:
                        if len(r) < 4 or r[1] is None:
                            continue
                        t_frac = float(r[1])
                        t_str = excel_time_to_str(t_frac)
                        ce_v = r[2] if len(r) > 2 else None
                        pe_v = r[3] if len(r) > 3 else None
                        if ce_v is not None and pe_v is not None:
                            points.append({
                                "time_str": t_str,
                                "ce_oi": int(round(float(ce_v))),
                                "pe_oi": int(round(float(pe_v))),
                            })
                    days[d_iso] = {"date": dt, "iso": d_iso, "points": points}
                elif sh_name == "Sheet4":
                    lot_rows = raw_rows
    return {"days": days, "lot_rows": lot_rows}


def _style_header(cell, bg="111827", fg="46F0A0"):
    cell.font = Font(name="Calibri", size=11, bold=True, color=fg)
    cell.fill = PatternFill("solid", fgColor=bg)
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    thin = Side(style="thin", color="334155")
    cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)


def _style_cell(cell, num_fmt=None, align="right", bold=False, color="111827"):
    cell.font = Font(name="Calibri", size=10, bold=bold, color=color)
    cell.alignment = Alignment(horizontal=align, vertical="center")
    if num_fmt:
        cell.number_format = num_fmt


def _cfg_chart(ch, lbl_skip=None, y_fmt="#,##0.00"):
    ch.style = 2
    ch.varyColors = False
    ch.x_axis.delete = False
    ch.y_axis.delete = False
    ch.x_axis.title = None
    ch.y_axis.title = None
    ch.x_axis.tickLblPos = "low"
    ch.y_axis.tickLblPos = "nextTo"
    ch.y_axis.number_format = y_fmt
    if lbl_skip:
        ch.x_axis.tickLblSkip = lbl_skip
    if ch.legend:
        ch.legend.position = "r"
        ch.legend.overlay = False


def _create_date_sheet(wb: openpyxl.Workbook, d_date: datetime.date, points: list[dict], spot_map: dict | None = None):
    """Creates a clean per-date sheet with 1 Diff (K) [(PE - CE) / 1000] chart."""
    sh_title = d_date.strftime("%d-%b-%Y")
    ws_d = wb.create_sheet(sh_title)
    ws_d["A1"] = "Date"
    ws_d["B1"] = d_date
    _style_header(ws_d["A1"], bg="1E293B", fg="FFFFFF")
    _style_cell(ws_d["B1"], "dd-mmm-yyyy", "center", bold=True)
    ws_d["D1"] = "Interval"
    ws_d["E1"] = "5 Minutes"
    _style_header(ws_d["D1"], bg="1E293B", fg="FFFFFF")
    _style_cell(ws_d["E1"], "@", "center", bold=True, color="10B981")

    for ci, h_txt in enumerate(["Time", "CE OI", "PE OI", "Total OI Diff (PE - CE)", "Diff (K)", "Spot"], start=2):
        _style_header(ws_d.cell(2, ci, h_txt))

    d_iso = d_date.strftime("%Y-%m-%d")
    dr = 3
    for pt in points:
        ws_d.cell(dr, 2, pt["time_str"]).number_format = "@"
        ws_d.cell(dr, 3, int(pt["ce_oi"])).number_format = "#,##0"
        ws_d.cell(dr, 4, int(pt["pe_oi"])).number_format = "#,##0"
        ws_d.cell(dr, 5, f"=D{dr}-C{dr}").number_format = "#,##0"
        ws_d.cell(dr, 6, f"=(D{dr}-C{dr})/1000").number_format = "#,##0.00"
        sp_v = pt.get("spot")
        if sp_v is None and spot_map:
            sp_v = spot_map.get((d_iso, pt["time_str"]))
        ws_d.cell(dr, 7, sp_v).number_format = "#,##0.00"
        _style_cell(ws_d.cell(dr, 5), "#,##0", bold=True, color="1D4ED8")
        _style_cell(ws_d.cell(dr, 6), "#,##0.00", bold=True, color="1D4ED8")
        dr += 1

    last_r = max(3, dr - 1)
    for col_l, wid in {"A": 9, "B": 11, "C": 14, "D": 14, "E": 22, "F": 12, "G": 12}.items():
        ws_d.column_dimensions[col_l].width = wid

    dc = LineChart()
    dc.title = f"Diff (K) = (PE OI - CE OI) / 1000 — {sh_title}"
    _cfg_chart(dc, y_fmt="#,##0.00")
    dc.width = 21
    dc.height = 12.0
    dc.add_data(Reference(ws_d, min_col=6, max_col=6, min_row=2, max_row=last_r), titles_from_data=True)
    dc.set_categories(Reference(ws_d, min_col=2, min_row=3, max_row=last_r))
    if dc.series:
        dc.series[0].graphicalProperties.line.solidFill = "2563EB"
        dc.series[0].graphicalProperties.line.width = 26000
    ws_d.add_chart(dc, "I2")


def create_monthly_workbook(
    out_path: str,
    live_rows: list[dict],
    per_day_data: list[tuple[datetime.date, list[dict]]],
    lot_rows: list | None = None,
    spot_map: dict | None = None,
) -> str:
    """Writes a monthly OI_Tracker_YYYY_MM.xlsx workbook with Live_OI, Daily_Summary, per-date sheets, and Lot_Calc."""
    wb = openpyxl.Workbook()
    ws_live = wb.active
    ws_live.title = "Live_OI"
    ws_live.views.sheetView[0].showGridLines = True

    headers = [
        "Time",                    # A
        "Spot Price",              # B
        "Total CE OI",             # C
        "Total PE OI",             # D
        "CE OI Change",            # E
        "PE OI Change",            # F
        "Chg Diff (PE - CE)",      # G
        "Total OI Diff (PE - CE)", # H
        "Total Diff (K)",          # I (Plotted in Chart)
        "PCR",                     # J
        "Bias",                    # K
        "Date",                    # L
    ]
    ws_live.append(headers)
    ws_live.row_dimensions[1].height = 24
    for col_idx in range(1, len(headers) + 1):
        _style_header(ws_live.cell(row=1, column=col_idx))

    row_num = 2
    for lr in live_rows:
        ws_live.append([
            lr["time_label"],
            lr["spot"],
            lr["ce_oi"],
            lr["pe_oi"],
            lr["ce_chg"],
            lr["pe_chg"],
            f"=F{row_num}-E{row_num}",
            f"=D{row_num}-C{row_num}",
            f"=(D{row_num}-C{row_num})/1000",
            f"=IF(C{row_num}>0,ROUND(D{row_num}/C{row_num},3),0)",
            f'=IF(H{row_num}>0,"BULLISH (PE>CE)",IF(H{row_num}<0,"BEARISH (CE>PE)","NEUTRAL"))',
            lr["date"],
        ])
        row_num += 1

    last_live_row = max(2, row_num - 1)
    for r in range(2, row_num):
        _style_cell(ws_live.cell(r, 1), "@", "center")
        _style_cell(ws_live.cell(r, 2), "#,##0.00")
        _style_cell(ws_live.cell(r, 3), "#,##0")
        _style_cell(ws_live.cell(r, 4), "#,##0")
        _style_cell(ws_live.cell(r, 5), "#,##0")
        _style_cell(ws_live.cell(r, 6), "#,##0")
        _style_cell(ws_live.cell(r, 7), "#,##0")
        _style_cell(ws_live.cell(r, 8), "#,##0", bold=True, color="1D4ED8")
        _style_cell(ws_live.cell(r, 9), "#,##0.00")
        _style_cell(ws_live.cell(r, 10), "0.000")
        _style_cell(ws_live.cell(r, 11), align="center", bold=True)
        _style_cell(ws_live.cell(r, 12), "dd-mmm-yyyy", "center")

    col_widths = {"A": 15, "B": 12, "C": 14, "D": 14, "E": 14, "F": 14, "G": 16, "H": 19, "I": 13, "J": 9, "K": 18, "L": 13}
    for c_let, w in col_widths.items():
        ws_live.column_dimensions[c_let].width = w

    tab = Table(displayName="tbl_LiveOI", ref=f"A1:L{last_live_row}")
    tab.tableStyleInfo = TableStyleInfo(
        name="TableStyleMedium9", showFirstColumn=False, showLastColumn=False, showRowStripes=True, showColumnStripes=False
    )
    ws_live.add_table(tab)
    ws_live.freeze_panes = "A2"

    ch_total_diff = LineChart()
    ch_total_diff.title = "NIFTY Diff (K) [(PE OI - CE OI) / 1000] | 5-Min Live + Last 3 Days"
    _cfg_chart(ch_total_diff, lbl_skip=6, y_fmt="#,##0.00")
    ch_total_diff.width = 24
    ch_total_diff.height = 14.0
    data_td = Reference(ws_live, min_col=9, max_col=9, min_row=1, max_row=last_live_row)
    cats_td = Reference(ws_live, min_col=1, min_row=2, max_row=last_live_row)
    ch_total_diff.add_data(data_td, titles_from_data=True)
    ch_total_diff.set_categories(cats_td)
    if ch_total_diff.series:
        ch_total_diff.series[0].graphicalProperties.line.solidFill = "2563EB"
        ch_total_diff.series[0].graphicalProperties.line.width = 28000
    ws_live.add_chart(ch_total_diff, "N2")

    # Summary Sheet: Daily_Summary
    ws_sum = wb.create_sheet("Daily_Summary")
    sum_headers = ["Date", "Spot Close", "Close CE OI", "Close PE OI", "Total Diff (PE - CE)", "Diff (K)", "EOD PCR", "Intraday Min Diff(K)", "Intraday Max Diff(K)", "Session Bias"]
    ws_sum.append(sum_headers)
    for c_i in range(1, len(sum_headers) + 1):
        _style_header(ws_sum.cell(1, c_i))

    sr = 2
    for d_date, pts in per_day_data:
        if not pts:
            continue
        last_pt = pts[-1]
        diffs_k = [(p["pe_oi"] - p["ce_oi"]) / 1000.0 for p in pts]
        d_iso = d_date.strftime("%Y-%m-%d")
        sp_close = last_pt.get("spot")
        if sp_close is None and spot_map:
            sp_close = spot_map.get((d_iso, last_pt["time_str"])) or spot_map.get((d_iso, "15:15")) or 0.0
        ws_sum.append([
            d_date.strftime("%d-%b-%Y"),
            sp_close or 0.0,
            int(last_pt["ce_oi"]),
            int(last_pt["pe_oi"]),
            f"=D{sr}-C{sr}",
            f"=(D{sr}-C{sr})/1000",
            f"=IF(C{sr}>0,ROUND(D{sr}/C{sr},3),0)",
            round(min(diffs_k), 2),
            round(max(diffs_k), 2),
            f'=IF(E{sr}>0,"BULLISH (PE>CE)",IF(E{sr}<0,"BEARISH (CE>PE)","NEUTRAL"))',
        ])
        _style_cell(ws_sum.cell(sr, 1), "@", "center", bold=True)
        _style_cell(ws_sum.cell(sr, 2), "#,##0.00")
        _style_cell(ws_sum.cell(sr, 3), "#,##0")
        _style_cell(ws_sum.cell(sr, 4), "#,##0")
        _style_cell(ws_sum.cell(sr, 5), "#,##0", bold=True, color="1D4ED8")
        _style_cell(ws_sum.cell(sr, 6), "#,##0.00")
        _style_cell(ws_sum.cell(sr, 7), "0.000")
        _style_cell(ws_sum.cell(sr, 8), "#,##0.00")
        _style_cell(ws_sum.cell(sr, 9), "#,##0.00")
        _style_cell(ws_sum.cell(sr, 10), align="center", bold=True)
        sr += 1

    for idx, wid in enumerate([13, 12, 14, 14, 21, 12, 10, 18, 18, 18], start=1):
        ws_sum.column_dimensions[get_column_letter(idx)].width = wid

    last_sum_row = max(2, sr - 1)
    bar = BarChart()
    bar.type = "col"
    bar.grouping = "clustered"
    bar.title = "Closing Diff (K) [(PE OI - CE OI) / 1000] Across Dates"
    _cfg_chart(bar, y_fmt="#,##0.00")
    bar.width = 20
    bar.height = 11.5
    bar.add_data(Reference(ws_sum, min_col=6, max_col=6, min_row=1, max_row=last_sum_row), titles_from_data=True)
    bar.set_categories(Reference(ws_sum, min_col=1, min_row=2, max_row=last_sum_row))
    if bar.series:
        bar.series[0].graphicalProperties.solidFill = "2563EB"
    ws_sum.add_chart(bar, "B7")

    # Separate Sheet for Each Date
    for d_date, pts in per_day_data:
        _create_date_sheet(wb, d_date, pts, spot_map=spot_map)

    if lot_rows:
        ws_lot = wb.create_sheet("Lot_Calc")
        for r_i, row_vals in enumerate(lot_rows, start=1):
            for c_i, val in enumerate(row_vals, start=1):
                if val is not None:
                    ws_lot.cell(r_i, c_i, val)

    wb.save(out_path)
    print(f"Created {out_path} | Live_OI rows={len(live_rows)} | Date sheets={len(per_day_data)}")
    return out_path


def extract_carryover_from_workbook(prev_path: str, max_days: int = 3) -> tuple[list[dict], list]:
    """Extracts last N trading days' Live_OI rows + Lot_Calc when rolling over into a new month."""
    if not os.path.exists(prev_path):
        return [], []
    wb = openpyxl.load_workbook(prev_path, data_only=True)
    live_rows: list[dict] = []
    if "Live_OI" in wb.sheetnames:
        ws = wb["Live_OI"]
        all_rows = []
        for r in range(2, ws.max_row + 1):
            t_lbl = ws.cell(r, 1).value
            ce = ws.cell(r, 3).value
            pe = ws.cell(r, 4).value
            dt_v = ws.cell(r, 12).value
            if not t_lbl or ce is None or pe is None:
                continue
            d_obj = dt_v.date() if isinstance(dt_v, datetime.datetime) else (dt_v or datetime.date.today())
            all_rows.append({
                "time_label": str(t_lbl),
                "spot": float(ws.cell(r, 2).value or 0.0),
                "ce_oi": int(round(float(ce))),
                "pe_oi": int(round(float(pe))),
                "ce_chg": int(round(float(ws.cell(r, 5).value or 0))),
                "pe_chg": int(round(float(ws.cell(r, 6).value or 0))),
                "date": d_obj,
            })
        distinct_dates = sorted({x["date"] for x in all_rows})[-max_days:]
        keep_set = set(distinct_dates)
        live_rows = [x for x in all_rows if x["date"] in keep_set]

    lot_rows = []
    if "Lot_Calc" in wb.sheetnames:
        ws_l = wb["Lot_Calc"]
        for r in range(1, ws_l.max_row + 1):
            row_vals = [ws_l.cell(r, c).value for c in range(1, ws_l.max_column + 1)]
            if any(v is not None for v in row_vals):
                lot_rows.append(row_vals)
    wb.close()
    return live_rows, lot_rows


def build_workbook(xlsb_path: str = XLSB_DEFAULT, out_path: str | None = None) -> str:
    parsed = parse_daily_xlsb(xlsb_path)
    days_dict = parsed["days"]
    spot_map = fetch_yahoo_nifty_15m()
    live_nse = fetch_live_nse_snapshot("NIFTY")

    sorted_days = sorted(days_dict.keys())[-3:]
    live_rows: list[dict] = []
    per_day_data: list[tuple[datetime.date, list[dict]]] = []

    nse_dt = None
    nse_iso = None
    if live_nse:
        try:
            nse_dt = datetime.datetime.strptime(live_nse["timestamp_str"], "%d-%b-%Y %H:%M:%S")
        except Exception:
            nse_dt = datetime.datetime.now(IST).replace(tzinfo=None)
        nse_iso = nse_dt.strftime("%Y-%m-%d")

    for d_iso in sorted_days:
        d_obj = days_dict[d_iso]
        pts = list(d_obj["points"])
        if not pts:
            continue
        base_ce = pts[0]["ce_oi"]
        base_pe = pts[0]["pe_oi"]
        last_spot = spot_map.get((d_iso, pts[0]["time_str"])) or spot_map.get((d_iso, "09:15")) or 25800.0
        day_lbl = d_obj["date"].strftime("%d-%b")
        enriched_pts = []
        for pt in pts:
            sp = spot_map.get((d_iso, pt["time_str"]), last_spot)
            last_spot = sp
            enriched_pts.append({"time_str": pt["time_str"], "ce_oi": pt["ce_oi"], "pe_oi": pt["pe_oi"], "spot": sp})
            live_rows.append({
                "time_label": f"{day_lbl} {pt['time_str']}",
                "spot": sp,
                "ce_oi": pt["ce_oi"],
                "pe_oi": pt["pe_oi"],
                "ce_chg": pt["ce_oi"] - base_ce,
                "pe_chg": pt["pe_oi"] - base_pe,
                "date": d_obj["date"],
            })

        if live_nse and nse_dt and nse_iso == d_iso:
            nse_t = nse_dt.strftime("%H:%M")
            if not enriched_pts or enriched_pts[-1]["time_str"] != nse_t:
                enriched_pts.append({"time_str": nse_t, "ce_oi": live_nse["ce_oi"], "pe_oi": live_nse["pe_oi"], "spot": live_nse["spot"]})
                live_rows.append({
                    "time_label": f"{day_lbl} {nse_t}",
                    "spot": live_nse["spot"],
                    "ce_oi": live_nse["ce_oi"],
                    "pe_oi": live_nse["pe_oi"],
                    "ce_chg": live_nse["ce_chg"],
                    "pe_chg": live_nse["pe_chg"],
                    "date": nse_dt.date(),
                })
        per_day_data.append((d_obj["date"], enriched_pts))

    # If live NSE date is newer than any XLSB date, start its sheet cleanly too
    if live_nse and nse_dt and nse_iso not in [d for d in sorted_days]:
        nse_t = nse_dt.strftime("%H:%M")
        per_day_data.append((nse_dt.date(), [{"time_str": nse_t, "ce_oi": live_nse["ce_oi"], "pe_oi": live_nse["pe_oi"], "spot": live_nse["spot"]}]))
        live_rows.append({
            "time_label": nse_dt.strftime("%d-%b %H:%M"),
            "spot": live_nse["spot"],
            "ce_oi": live_nse["ce_oi"],
            "pe_oi": live_nse["pe_oi"],
            "ce_chg": live_nse["ce_chg"],
            "pe_chg": live_nse["pe_chg"],
            "date": nse_dt.date(),
        })

    target_date = nse_dt.date() if nse_dt else (per_day_data[-1][0] if per_day_data else datetime.date.today())
    dest = out_path or monthly_workbook_path(HERE, target_date)
    return create_monthly_workbook(dest, live_rows, per_day_data, lot_rows=parsed["lot_rows"], spot_map=spot_map)


if __name__ == "__main__":
    p_arg = sys.argv[1] if len(sys.argv) > 1 else XLSB_DEFAULT
    build_workbook(p_arg)
