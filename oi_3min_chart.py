"""Live NSE 5-Minute Option Interest Tracker -> Monthly Excel Workbooks + Auto Per-Date Sheets."""
from __future__ import annotations

import argparse
import csv
import datetime
import glob
try:
    import msvcrt
except ImportError:
    msvcrt = None
import os
import sys
import time

os.environ.setdefault("OPENBLAS_NUM_THREADS", "1")
os.environ.setdefault("OMP_NUM_THREADS", "1")
os.environ.setdefault("MKL_NUM_THREADS", "1")

import requests
import truststore
try:
    import xlwings as xw
except ImportError:
    xw = None

HERE = os.path.dirname(os.path.abspath(__file__))
if HERE not in sys.path:
    sys.path.insert(0, HERE)

from setup_tracker import (  # noqa: E402
    create_monthly_workbook,
    extract_carryover_from_workbook,
    monthly_workbook_path,
)
from daily_archive import sync_archive_from_monthly  # noqa: E402
from gsheets_sync import sync_tick_to_gsheets  # noqa: E402

truststore.inject_into_ssl()

BACKUP_CSV = os.path.join(HERE, "live_oi_backup.csv")
LIVE_WALLS_JSON = os.path.join(HERE, "live_oi_walls.json")
DAILY_ARCHIVE_DIR = os.path.join(HERE, "daily_archive")
LOCK_FILE = os.path.join(HERE, ".oi_updater.lock")
IST = datetime.timezone(datetime.timedelta(hours=5, minutes=30))
HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36",
    "Accept": "*/*",
    "Accept-Language": "en-US,en;q=0.9",
    "Referer": "https://www.nseindia.com/option-chain",
}


def now_ist() -> datetime.datetime:
    return datetime.datetime.now(IST)


def get_nse_session() -> requests.Session:
    session = requests.Session()
    session.get("https://www.nseindia.com/option-chain", headers=HEADERS, timeout=15)
    return session


def fetch_oi_data(session: requests.Session, symbol: str = "NIFTY") -> dict:
    """Fetches live NSE Option Chain v3 nearest-expiry aggregate OI & Spot."""
    sym = symbol.upper().strip()
    opt_type = "Indices" if sym in ("NIFTY", "BANKNIFTY", "FINNIFTY", "MIDCPNIFTY", "NIFTYNXT50") else "Equities"

    info_url = f"https://www.nseindia.com/api/option-chain-contract-info?symbol={sym}"
    r_info = session.get(info_url, headers=HEADERS, timeout=15)
    r_info.raise_for_status()
    expiries = (r_info.json() or {}).get("expiryDates") or []
    if not expiries:
        raise RuntimeError(f"No expiryDates returned for {sym}")
    current_expiry = expiries[0]

    oc_url = f"https://www.nseindia.com/api/option-chain-v3?type={opt_type}&symbol={sym}&expiry={current_expiry}"
    r_oc = session.get(oc_url, headers=HEADERS, timeout=15)
    r_oc.raise_for_status()
    data = r_oc.json()
    records = data.get("records") or {}
    rows = records.get("data") or []
    if not rows:
        raise RuntimeError(f"Empty records.data for {sym} expiry {current_expiry}")

    spot = float(records.get("underlyingValue") or 0.0)
    ts_str = str(records.get("timestamp") or "")
    try:
        nse_dt = datetime.datetime.strptime(ts_str, "%d-%b-%Y %H:%M:%S")
    except Exception:
        nse_dt = now_ist().replace(tzinfo=None)

    total_ce_oi = 0
    total_pe_oi = 0
    chg_ce_oi = 0
    chg_pe_oi = 0
    ce_by_strike: dict[float, int] = {}
    pe_by_strike: dict[float, int] = {}
    for item in rows:
        strike_top = item.get("strikePrice")
        if "CE" in item and isinstance(item["CE"], dict):
            oi_v = int(item["CE"].get("openInterest") or 0)
            total_ce_oi += oi_v
            chg_ce_oi += int(item["CE"].get("changeinOpenInterest") or 0)
            st_px = float(item["CE"].get("strikePrice") or strike_top or 0.0)
            if st_px > 0 and oi_v > 0:
                ce_by_strike[st_px] = ce_by_strike.get(st_px, 0) + oi_v
        if "PE" in item and isinstance(item["PE"], dict):
            oi_v = int(item["PE"].get("openInterest") or 0)
            total_pe_oi += oi_v
            chg_pe_oi += int(item["PE"].get("changeinOpenInterest") or 0)
            st_px = float(item["PE"].get("strikePrice") or strike_top or 0.0)
            if st_px > 0 and oi_v > 0:
                pe_by_strike[st_px] = pe_by_strike.get(st_px, 0) + oi_v

    max_ce_strike = max(ce_by_strike, key=lambda k: ce_by_strike[k]) if ce_by_strike else 0.0
    max_pe_strike = max(pe_by_strike, key=lambda k: pe_by_strike[k]) if pe_by_strike else 0.0

    return {
        "nse_dt": nse_dt,
        "expiry": current_expiry,
        "spot": spot,
        "ce_oi": total_ce_oi,
        "pe_oi": total_pe_oi,
        "ce_chg": chg_ce_oi,
        "pe_chg": chg_pe_oi,
        "total_diff": total_pe_oi - total_ce_oi,
        "max_ce_strike": round(max_ce_strike, 2),
        "max_ce_oi": ce_by_strike.get(max_ce_strike, 0),
        "max_pe_strike": round(max_pe_strike, 2),
        "max_pe_oi": pe_by_strike.get(max_pe_strike, 0),
    }


def save_live_walls_json(symbol: str, snap: dict, base_dir: str = HERE) -> None:
    """Persists latest nearest-expiry Max CE/PE Resistance & Support strike levels for live wall guard."""
    import json
    max_ce = float(snap.get("max_ce_strike") or 0.0)
    max_pe = float(snap.get("max_pe_strike") or 0.0)
    if max_ce <= 0.0 and max_pe <= 0.0:
        return
    out_file = os.path.join(base_dir, "live_oi_walls.json")
    tmp_file = out_file + ".tmp"
    payload = {
        "symbol": symbol.upper(),
        "date_iso": snap["nse_dt"].strftime("%Y-%m-%d"),
        "time": snap["nse_dt"].strftime("%H:%M"),
        "expiry": str(snap.get("expiry") or ""),
        "spot": float(snap.get("spot") or 0.0),
        "max_ce_strike": max_ce,
        "max_ce_oi": int(snap.get("max_ce_oi") or 0),
        "max_pe_strike": max_pe,
        "max_pe_oi": int(snap.get("max_pe_oi") or 0),
    }
    try:
        with open(tmp_file, "w", encoding="utf-8") as f:
            json.dump(payload, f, indent=2)
        os.replace(tmp_file, out_file)
    except Exception:
        pass


def append_csv_backup(symbol: str, snap: dict) -> None:
    new_file = not os.path.exists(BACKUP_CSV)
    with open(BACKUP_CSV, "a", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        if new_file:
            w.writerow(["DateTime_IST", "Symbol", "Expiry", "Spot", "Total_CE_OI", "Total_PE_OI", "Total_Diff_PE_minus_CE", "CE_OI_Chg", "PE_OI_Chg"])
        w.writerow([
            snap["nse_dt"].strftime("%Y-%m-%d %H:%M:%S"),
            symbol,
            snap["expiry"],
            snap["spot"],
            snap["ce_oi"],
            snap["pe_oi"],
            snap["total_diff"],
            snap["ce_chg"],
            snap["pe_chg"],
        ])


def _close_open_workbook_if_any(excel_path: str) -> None:
    abs_path = os.path.abspath(excel_path).lower()
    try:
        for app in xw.apps:
            try:
                for book in list(app.books):
                    try:
                        if os.path.abspath(book.fullname).lower() == abs_path:
                            book.save()
                            book.close()
                    except Exception:
                        continue
            except Exception:
                continue
    except Exception:
        pass


def ensure_monthly_workbook(base_dir: str, dt: datetime.date | datetime.datetime) -> str:
    """Returns active monthly OI_Tracker_YYYY_MM.xlsx path, creating a new file cleanly when a new month starts."""
    target = monthly_workbook_path(base_dir, dt)
    if os.path.exists(target):
        return target

    # Look for previous month's workbook (or fallback OI_Tracker.xlsx) to carry forward last 3 trading days & Lot_Calc
    candidates = sorted(
        p for p in glob.glob(os.path.join(base_dir, "OI_Tracker_*.xlsx"))
        if os.path.abspath(p).lower() != os.path.abspath(target).lower()
    )
    if not candidates and os.path.exists(os.path.join(base_dir, "OI_Tracker.xlsx")):
        candidates = [os.path.join(base_dir, "OI_Tracker.xlsx")]

    carry_rows, lot_rows = ([], [])
    if candidates:
        prev_file = candidates[-1]
        _close_open_workbook_if_any(prev_file)
        carry_rows, lot_rows = extract_carryover_from_workbook(prev_file, max_days=3)

    d_only = dt.date() if isinstance(dt, datetime.datetime) else dt
    create_monthly_workbook(target, live_rows=carry_rows, per_day_data=[], lot_rows=lot_rows)
    print(f"[MONTH ROLLOVER] Created new monthly workbook for {d_only.strftime('%B %Y')}: {target}")
    return target


def _get_or_open_workbook(excel_path: str, headless: bool = False) -> tuple[xw.Book, xw.App | None]:
    abs_path = os.path.abspath(excel_path)
    try:
        for app in xw.apps:
            try:
                for book in app.books:
                    try:
                        if os.path.abspath(book.fullname).lower() == abs_path.lower():
                            return book, None
                    except Exception:
                        continue
            except Exception:
                continue
    except Exception:
        pass

    if headless:
        app = xw.App(visible=False, add_book=False)
        return app.books.open(abs_path), app

    try:
        return xw.Book(abs_path), None
    except Exception:
        app = xw.App(visible=True, add_book=False)
        return app.books.open(abs_path), None


def _sync_live_oi_sheet(wb: xw.Book, snap: dict) -> int:
    sh = wb.sheets["Live_OI"]
    last_row = max(1, sh.range("A" + str(sh.cells.last_cell.row)).end("up").row)
    prev_val = sh.range(f"A{last_row}").value if last_row >= 2 else None
    nse_dt_naive = snap["nse_dt"].replace(tzinfo=None, second=0, microsecond=0)
    nse_lbl = nse_dt_naive.strftime("%d-%b %H:%M")

    is_same_slot = (str(prev_val or "").strip() == nse_lbl)
    target_row = last_row if is_same_slot else (last_row + 1)

    sh.range(f"A{target_row}").number_format = "@"
    sh.range(f"B{target_row}").number_format = "#,##0.00"
    sh.range(f"C{target_row}:H{target_row}").number_format = "#,##0"
    sh.range(f"I{target_row}").number_format = "#,##0.00"
    sh.range(f"J{target_row}").number_format = "0.000"
    sh.range(f"L{target_row}").number_format = "dd-mmm-yyyy"

    sh.range(f"A{target_row}:L{target_row}").value = [
        nse_lbl,
        snap["spot"],
        snap["ce_oi"],
        snap["pe_oi"],
        snap["ce_chg"],
        snap["pe_chg"],
        f"=F{target_row}-E{target_row}",
        f"=D{target_row}-C{target_row}",
        f"=(D{target_row}-C{target_row})/1000",
        f"=IF(C{target_row}>0,ROUND(D{target_row}/C{target_row},3),0)",
        f'=IF(H{target_row}>0,"BULLISH (PE>CE)",IF(H{target_row}<0,"BEARISH (CE>PE)","NEUTRAL"))',
        nse_dt_naive.date(),
    ]

    try:
        lo = sh.api.ListObjects("tbl_LiveOI")
        lo.Resize(sh.range(f"A1:L{target_row}").api)
    except Exception:
        pass

    for ch in sh.charts:
        try:
            c_api = ch.api[1]
            c_api.HasTitle = True
            c_api.ChartTitle.Text = "NIFTY Diff (K) [(PE OI - CE OI) / 1000] | 5-Min Live + Last 3 Days"
            if c_api.SeriesCollection().Count == 0:
                c_api.SeriesCollection().NewSeries()
            ser = c_api.SeriesCollection(1)
            ser.XValues = sh.range(f"A2:A{target_row}").api
            ser.Values = sh.range(f"I2:I{target_row}").api
            try:
                ser.Name = f"='{sh.name}'!$I$1"
                c_api.Axes(2).TickLabels.NumberFormat = "#,##0.00"
            except Exception:
                pass
        except Exception:
            pass

    return target_row


def _create_date_sheet_com(wb: xw.Book, sh_name: str, d_date: datetime.date) -> xw.Sheet:
    """Automatically creates and styles a new DD-MMM-YYYY sheet with a live Diff (K) chart."""
    names = [s.name for s in wb.sheets]
    if "Lot_Calc" in names:
        sh = wb.sheets.add(sh_name, before=wb.sheets["Lot_Calc"])
    else:
        sh = wb.sheets.add(sh_name, after=wb.sheets[-1])

    sh.range("A1").value = "Date"
    sh.range("B1").value = d_date
    sh.range("B1").number_format = "dd-mmm-yyyy"
    sh.range("D1").value = "Interval"
    sh.range("E1").value = "5 Minutes"
    for rng in ("A1", "D1"):
        sh.range(rng).color = (30, 41, 59)
        sh.range(rng).api.Font.Color = 0xFFFFFF
        sh.range(rng).api.Font.Bold = True
    sh.range("B1").api.Font.Bold = True
    sh.range("E1").api.Font.Bold = True
    sh.range("E1").api.Font.Color = 0x81B910  # BGR for #10B981

    sh.range("B2:G2").value = ["Time", "CE OI", "PE OI", "Total OI Diff (PE - CE)", "Diff (K)", "Spot"]
    hdr = sh.range("B2:G2")
    hdr.color = (17, 24, 39)
    hdr.api.Font.Bold = True
    hdr.api.Font.Color = 0xA0F046  # BGR for #46F0A0
    hdr.api.HorizontalAlignment = -4108  # xlCenter

    for col_l, wid in {"A": 9, "B": 11, "C": 14, "D": 14, "E": 22, "F": 12, "G": 12}.items():
        sh.range(f"{col_l}:{col_l}").column_width = wid

    ch = sh.charts.add(left=sh.range("I2").left, top=sh.range("I2").top, width=540, height=300)
    ch.chart_type = "line"
    c_api = ch.api[1]
    c_api.HasTitle = True
    c_api.ChartTitle.Text = f"Diff (K) = (PE OI - CE OI) / 1000 — {sh_name}"
    while c_api.SeriesCollection().Count > 0:
        c_api.SeriesCollection(1).Delete()
    ser = c_api.SeriesCollection().NewSeries()
    ser.XValues = sh.range("B3:B3").api
    ser.Values = sh.range("F3:F3").api
    try:
        ser.Name = f"='{sh_name}'!$F$2"
        ser.Format.Line.ForeColor.RGB = 0xEB6325  # BGR for #2563EB
        ser.Format.Line.Weight = 2.25
        c_api.Axes(2).TickLabels.NumberFormat = "#,##0.00"
    except Exception:
        pass
    return sh


def _sync_date_sheet(wb: xw.Book, snap: dict) -> tuple[str, int]:
    """Writes each 5-min row into that date's own sheet (creating the sheet automatically if new date)."""
    nse_dt_naive = snap["nse_dt"].replace(tzinfo=None, second=0, microsecond=0)
    sh_name = nse_dt_naive.strftime("%d-%b-%Y")
    existing = [s.name for s in wb.sheets]
    if sh_name not in existing:
        sh = _create_date_sheet_com(wb, sh_name, nse_dt_naive.date())
        target_row = 3
    else:
        sh = wb.sheets[sh_name]
        last_row = max(2, sh.range("B" + str(sh.cells.last_cell.row)).end("up").row)
        prev_t = sh.range(f"B{last_row}").value if last_row >= 3 else None
        t_lbl = nse_dt_naive.strftime("%H:%M")
        target_row = last_row if (str(prev_t or "").strip() == t_lbl) else (last_row + 1)

    t_lbl = nse_dt_naive.strftime("%H:%M")
    sh.range(f"B{target_row}").number_format = "@"
    sh.range(f"C{target_row}:E{target_row}").number_format = "#,##0"
    sh.range(f"F{target_row}:G{target_row}").number_format = "#,##0.00"
    sh.range(f"B{target_row}:G{target_row}").value = [
        t_lbl,
        snap["ce_oi"],
        snap["pe_oi"],
        f"=D{target_row}-C{target_row}",
        f"=(D{target_row}-C{target_row})/1000",
        snap["spot"],
    ]
    if str(sh.range("E1").value or "").strip() != "5 Minutes":
        sh.range("E1").value = "5 Minutes"
    sh.range(f"E{target_row}").api.Font.Bold = True
    sh.range(f"F{target_row}").api.Font.Bold = True
    sh.range(f"F{target_row}").api.Font.Color = 0xD84E1D  # BGR for #1D4ED8

    for ch in sh.charts:
        try:
            c_api = ch.api[1]
            c_api.HasTitle = True
            c_api.ChartTitle.Text = f"Diff (K) = (PE OI - CE OI) / 1000 — {sh_name}"
            if c_api.SeriesCollection().Count == 0:
                c_api.SeriesCollection().NewSeries()
            ser = c_api.SeriesCollection(1)
            ser.XValues = sh.range(f"B3:B{target_row}").api
            ser.Values = sh.range(f"F3:F{target_row}").api
            try:
                ser.Name = f"='{sh_name}'!$F$2"
                ser.HasDataLabels = False
                c_api.Axes(1).TickLabelPosition = -4134  # xlLow (bottom)
                c_api.Axes(2).TickLabels.NumberFormat = "#,##0.00"
                c_api.Axes(2).TickLabels.Font.Size = 9
            except Exception:
                pass
        except Exception:
            pass
    return sh_name, target_row


def _norm_summary_date(val) -> str:
    if isinstance(val, (datetime.datetime, datetime.date)):
        return val.strftime("%d-%b-%Y")
    if isinstance(val, (int, float)) and val > 30000:
        d = datetime.date(1899, 12, 30) + datetime.timedelta(days=int(round(val)))
        return d.strftime("%d-%b-%Y")
    return str(val or "").strip()


def _sync_summary_sheet(wb: xw.Book, snap: dict, date_sheet_name: str, date_last_row: int) -> None:
    """Keeps Daily_Summary (and its Diff (K) bar chart) current with today's session stats."""
    if "Daily_Summary" not in [s.name for s in wb.sheets]:
        return
    sh = wb.sheets["Daily_Summary"]
    d_sh = wb.sheets[date_sheet_name]
    diff_vals = d_sh.range(f"F3:F{date_last_row}").value
    if not isinstance(diff_vals, list):
        diff_vals = [diff_vals]
    numeric_diffs = [float(v) for v in diff_vals if v is not None]
    min_k = round(min(numeric_diffs), 2) if numeric_diffs else round(snap["total_diff"] / 1000.0, 2)
    max_k = round(max(numeric_diffs), 2) if numeric_diffs else round(snap["total_diff"] / 1000.0, 2)

    last_row = max(1, sh.range("A" + str(sh.cells.last_cell.row)).end("up").row)
    target_row = last_row + 1
    for r in range(2, last_row + 1):
        if _norm_summary_date(sh.range(f"A{r}").value) == date_sheet_name:
            target_row = r
            break

    sh.range(f"A{target_row}").number_format = "@"
    sh.range(f"B{target_row}").number_format = "#,##0.00"
    sh.range(f"C{target_row}:E{target_row}").number_format = "#,##0"
    sh.range(f"F{target_row}").number_format = "#,##0.00"
    sh.range(f"G{target_row}").number_format = "0.000"
    sh.range(f"H{target_row}:I{target_row}").number_format = "#,##0.00"
    sh.range(f"A{target_row}:J{target_row}").value = [
        date_sheet_name,
        snap["spot"],
        snap["ce_oi"],
        snap["pe_oi"],
        f"=D{target_row}-C{target_row}",
        f"=(D{target_row}-C{target_row})/1000",
        f"=IF(C{target_row}>0,ROUND(D{target_row}/C{target_row},3),0)",
        min_k,
        max_k,
        f'=IF(E{target_row}>0,"BULLISH (PE>CE)",IF(E{target_row}<0,"BEARISH (CE>PE)","NEUTRAL"))',
    ]

    final_last = max(last_row, target_row)
    for ch in sh.charts:
        try:
            c_api = ch.api[1]
            c_api.HasTitle = True
            c_api.ChartTitle.Text = "Closing Diff (K) [(PE OI - CE OI) / 1000] Across Dates"
            if c_api.SeriesCollection().Count == 0:
                c_api.SeriesCollection().NewSeries()
            ser = c_api.SeriesCollection(1)
            ser.XValues = sh.range(f"A2:A{final_last}").api
            ser.Values = sh.range(f"F2:F{final_last}").api
            try:
                ser.Name = "='Daily_Summary'!$F$1"
                ser.Format.Fill.ForeColor.RGB = 0xEB6325
                c_api.Axes(1).TickLabelPosition = -4134  # xlLow (bottom)
                c_api.Axes(2).TickLabels.NumberFormat = "#,##0.00"
            except Exception:
                pass
        except Exception:
            pass


def update_once(
    symbol: str,
    excel_override: str | None,
    session: requests.Session,
    headless: bool = False,
    snap_override: dict | None = None,
    base_dir: str = HERE,
    sync_gsheets: bool = True,
) -> tuple[dict, requests.Session, str]:
    if snap_override is not None:
        snap = snap_override
    else:
        try:
            snap = fetch_oi_data(session, symbol)
        except Exception:
            session = get_nse_session()
            snap = fetch_oi_data(session, symbol)

    excel_path = excel_override or ensure_monthly_workbook(base_dir, snap["nse_dt"])

    last_err = None
    live_row = 0
    sh_name = ""
    for attempt in range(3):
        wb, owned_app = _get_or_open_workbook(excel_path, headless=headless)
        try:
            live_row = _sync_live_oi_sheet(wb, snap)
            sh_name, date_row = _sync_date_sheet(wb, snap)
            wb.app.calculate()
            _sync_summary_sheet(wb, snap, sh_name, date_row)
            wb.app.calculate()
            wb.save()
            last_err = None
            break
        except Exception as exc:
            last_err = exc
            if attempt < 2:
                time.sleep(1.5)
        finally:
            if owned_app is not None:
                wb.close()
                owned_app.quit()
    if last_err is not None:
        raise last_err

    append_csv_backup(symbol, snap)
    save_live_walls_json(symbol, snap, base_dir=base_dir)
    try:
        archived_files = sync_archive_from_monthly(
            excel_path, DAILY_ARCHIVE_DIR, target_date=snap["nse_dt"].date(), symbol=symbol
        )
        arch_tag = f" & {os.path.basename(archived_files[0])}" if archived_files else ""
    except Exception as exc:
        print(f"[ARCHIVE WARN] {exc}")
        arch_tag = ""
    if sync_gsheets and snap_override is None:
        sync_tick_to_gsheets(snap, excel_path=excel_path)
    tot_diff = snap["pe_oi"] - snap["ce_oi"]
    t_lbl = snap["nse_dt"].strftime("%Y-%m-%d %H:%M")
    print(
        f"[{t_lbl}] {symbol} ({snap['expiry']}) Spot: {snap['spot']:,.2f} | "
        f"CE OI: {snap['ce_oi']:,} | PE OI: {snap['pe_oi']:,} | "
        f"Total Diff (PE - CE): {tot_diff:+,} -> {os.path.basename(excel_path)} [{sh_name}] & Live_OI!R{live_row}{arch_tag}"
    )
    return snap, session, excel_path


def _acquire_single_instance_lock():
    """Prevents multiple duplicate live tracker daemons from writing to Excel simultaneously."""
    if msvcrt is None:
        return None
    fp = open(LOCK_FILE, "a+", encoding="utf-8")
    try:
        fp.seek(0)
        msvcrt.locking(fp.fileno(), msvcrt.LK_NBLCK, 1)
    except OSError:
        fp.close()
        return None
    fp.seek(0)
    fp.truncate()
    fp.write(f"{os.getpid()}\n")
    fp.flush()
    return fp


def main() -> None:
    parser = argparse.ArgumentParser(description="Live NSE Option Interest 5-Minute Monthly Excel Updater")
    parser.add_argument("--symbol", default="NIFTY", help="NSE symbol (NIFTY, BANKNIFTY, FINNIFTY)")
    parser.add_argument("--excel", default=None, help="Optional fixed workbook path (default: auto monthly OI_Tracker_YYYY_MM.xlsx)")
    parser.add_argument("--interval", type=int, default=300, help="Update interval in seconds (default 300s = 5 min)")
    parser.add_argument("--once", action="store_true", help="Fetch once right now, update Excel & exit")
    parser.add_argument("--headless", action="store_true", help="Update Excel invisibly in background when --once is used")
    args = parser.parse_args()

    session = get_nse_session()
    if args.once:
        update_once(args.symbol, args.excel, session, headless=args.headless)
        return

    lock_fp = _acquire_single_instance_lock()
    if lock_fp is None:
        print(f"[INFO] Another NSE OI tracker daemon is already running (lock: {LOCK_FILE}). Exiting cleanly.")
        return

    cur_file = args.excel or ensure_monthly_workbook(HERE, now_ist())
    try:
        synced = sync_archive_from_monthly(cur_file, DAILY_ARCHIVE_DIR, target_date=None, symbol=args.symbol)
        if synced:
            print(f"[ARCHIVE] Synced {len(synced)} daily Excel file(s) -> {DAILY_ARCHIVE_DIR}")
    except Exception as exc:
        print(f"[ARCHIVE WARN] Initial sync skipped: {exc}")
    mins = max(1, round(args.interval / 60))
    print(f"Tracking {args.symbol} every {mins} minutes ({args.interval}s) -> {cur_file} (09:15-15:30 IST). Press Ctrl+C to stop.")
    initial_done = False

    while True:
        cur = now_ist()
        in_market = datetime.time(9, 15) <= cur.time() <= datetime.time(15, 31)
        if in_market or not initial_done:
            try:
                _, session, _ = update_once(args.symbol, args.excel, session, headless=args.headless)
                initial_done = True
            except Exception as e:
                print(f"[{cur.strftime('%H:%M:%S')}] Error: {e} — Refreshing NSE session...")
                try:
                    session = get_nse_session()
                except Exception:
                    pass
        else:
            print(f"[{cur.strftime('%H:%M:%S')}] Outside NSE hours (09:15-15:30 IST). Waiting...")

        now_sec = now_ist().minute * 60 + now_ist().second
        wait_s = args.interval - (now_sec % args.interval)
        if wait_s <= 0:
            wait_s = args.interval
        for _ in range(wait_s):
            time.sleep(1)


if __name__ == "__main__":
    main()
