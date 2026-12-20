"""Multi-Device Browser Viewer for NSE 5-Minute Diff (K) (LAN + Desktop + Mobile)."""
from __future__ import annotations

import csv
import datetime
import glob
import io
import os
import re
import socket
import sys
import threading
import time

os.environ.setdefault("OPENBLAS_NUM_THREADS", "1")
os.environ.setdefault("OMP_NUM_THREADS", "1")
os.environ.setdefault("MKL_NUM_THREADS", "1")

from fastapi import FastAPI, Query
from fastapi.middleware.cors import CORSMiddleware
from fastapi.middleware.gzip import GZipMiddleware
from fastapi.responses import FileResponse, JSONResponse, Response
from fastapi.staticfiles import StaticFiles
import openpyxl
import uvicorn

HERE = os.path.dirname(os.path.abspath(__file__))
if HERE not in sys.path:
    sys.path.insert(0, HERE)

from daily_archive import (  # noqa: E402
    IST,
    archive_filename,
    classify_oi_trends,
    extract_date_rows_from_workbook,
    list_archives,
    save_day_workbook,
    sync_archive_from_monthly,
)
from dominant_fusion import run_dominant_fusion  # noqa: E402
from gsheets_sync import get_gsheets_status  # noqa: E402
from nse_backtest import run_nse_1month_backtest  # noqa: E402
from setup_tracker import monthly_workbook_path  # noqa: E402
import oi_3min_chart as tracker  # noqa: E402

STATIC_DIR = os.path.join(HERE, "static")
ARCHIVE_DIR = os.path.join(HERE, "daily_archive")
os.makedirs(STATIC_DIR, exist_ok=True)
os.makedirs(ARCHIVE_DIR, exist_ok=True)
PORT = int(os.environ.get("OI_VIEWER_PORT", "8060"))

_refresh_lock = threading.Lock()
_last_refresh_ts = 0.0

app = FastAPI(title="NSE 5-Min Diff (K) Multi-Device Viewer", version="1.0.0")
app.add_middleware(CORSMiddleware, allow_origins=["*"], allow_methods=["*"], allow_headers=["*"])
app.add_middleware(GZipMiddleware, minimum_size=1024)
app.mount("/static", StaticFiles(directory=STATIC_DIR), name="static")


def detect_lan_ips() -> list[str]:
    ips = []
    try:
        s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
        s.connect(("8.8.8.8", 80))
        ip = s.getsockname()[0]
        s.close()
        if ip and not ip.startswith("127."):
            ips.append(ip)
    except Exception:
        pass
    try:
        for res in socket.getaddrinfo(socket.gethostname(), None, socket.AF_INET):
            ip = res[4][0]
            if ip and not ip.startswith("127.") and ip not in ips:
                ips.append(ip)
    except Exception:
        pass
    return ips


def active_workbook_path() -> str | None:
    cur = monthly_workbook_path(HERE)
    if os.path.exists(cur):
        return cur
    files = sorted(glob.glob(os.path.join(HERE, "OI_Tracker_*.xlsx")))
    if files:
        return files[-1]
    legacy = os.path.join(HERE, "OI_Tracker.xlsx")
    return legacy if os.path.exists(legacy) else None


def _num(v, default=0.0) -> float:
    try:
        if v is None or isinstance(v, str) and v.startswith("="):
            return default
        return float(v)
    except Exception:
        return default


def _load_oi_walls(today_iso: str) -> dict:
    """Loads live Max CE/PE OI walls for today, falling back to latest NSE BhavCopy wall cache."""
    import json
    walls_path = os.path.join(HERE, "live_oi_walls.json")
    if os.path.exists(walls_path):
        try:
            with open(walls_path, "r", encoding="utf-8") as f:
                data = json.load(f)
            if isinstance(data, dict) and data.get("date_iso") == today_iso:
                return data
        except Exception:
            pass
    bhav_path = os.path.join(HERE, "nse_bhav_cache.json")
    if os.path.exists(bhav_path):
        try:
            with open(bhav_path, "r", encoding="utf-8") as f:
                bh = json.load(f)
            if isinstance(bh, dict) and bh:
                prev_keys = [k for k in sorted(bh.keys()) if k < today_iso]
                day_lbl = prev_keys[-1] if prev_keys else sorted(bh.keys())[-1]
                target = bh.get(day_lbl)
                if isinstance(target, dict) and (target.get("max_ce_strike") or target.get("max_pe_strike")):
                    return {
                        "source": "PREV_DAY_BHAVCOPY",
                        "date_iso": day_lbl,
                        "max_ce_strike": float(target.get("max_ce_strike") or 0.0),
                        "max_pe_strike": float(target.get("max_pe_strike") or 0.0),
                    }
        except Exception:
            pass
    return {}


def read_sheet_payload(selected_sheet: str = "", force_spot_refresh: bool = False) -> dict:
    """Today-only live payload + Dominant v9.3 Spot/CE-PE Blast fusion."""
    wb_path = active_workbook_path()
    lan_ips = detect_lan_ips()
    share_urls = [f"http://{ip}:{PORT}" for ip in lan_ips] + [f"http://127.0.0.1:{PORT}"]
    gs_status = get_gsheets_status()

    today_dt = datetime.datetime.now(IST).date()
    today_iso = today_dt.strftime("%Y-%m-%d")
    today_sh = today_dt.strftime("%d-%b-%Y")
    today_prefix = today_dt.strftime("%d-%b ")
    archives = list_archives(ARCHIVE_DIR)

    # Collect all available dates (today + saved daily archives + monthly workbook date tabs)
    date_map: dict[str, datetime.date] = {today_sh: today_dt}
    for a in archives:
        fn = str(a.get("filename") or "")
        m = re.search(r"(\d{4}-\d{2}-\d{2})", fn)
        if m:
            try:
                ad = datetime.datetime.strptime(m.group(1), "%Y-%m-%d").date()
                date_map[ad.strftime("%d-%b-%Y")] = ad
            except Exception:
                pass
    if wb_path and os.path.exists(wb_path):
        try:
            wb_tmp = openpyxl.load_workbook(wb_path, read_only=True, data_only=True)
            for sn in wb_tmp.sheetnames:
                if re.match(r"^\d{2}-[A-Za-z]{3}-\d{4}$", sn):
                    try:
                        sd = datetime.datetime.strptime(sn, "%d-%b-%Y").date()
                        date_map[sn] = sd
                    except Exception:
                        pass
            wb_tmp.close()
        except Exception:
            pass

    available_sheets = [k for k, _ in sorted(date_map.items(), key=lambda kv: kv[1], reverse=True)]
    target_sh = selected_sheet if (selected_sheet and selected_sheet in date_map) else today_sh
    target_dt = date_map.get(target_sh, today_dt)
    target_iso = target_dt.strftime("%Y-%m-%d")
    is_today = (target_sh == today_sh)
    oi_walls = _load_oi_walls(target_iso)

    if not wb_path or not os.path.exists(wb_path):
        rows_from_arch = []
        arch_path = os.path.join(ARCHIVE_DIR, archive_filename(target_dt))
        if os.path.exists(arch_path):
            try:
                wb_a = openpyxl.load_workbook(arch_path, read_only=True, data_only=True)
                ws_a = wb_a[wb_a.sheetnames[0]]
                for idx, r in enumerate(ws_a.iter_rows(values_only=True), start=1):
                    if idx <= 2 or not r or r[0] is None or r[2] is None or r[3] is None:
                        continue
                    ce = int(round(_num(r[2])))
                    pe = int(round(_num(r[3])))
                    tot_diff = pe - ce
                    pcr = round(pe / ce, 3) if ce > 0 else 0.0
                    rows_from_arch.append({
                        "time": str(r[0]),
                        "spot": round(_num(r[1]), 2),
                        "ce_oi": ce,
                        "pe_oi": pe,
                        "total_diff": tot_diff,
                        "diff_k": round(tot_diff / 1000.0, 2),
                        "pcr": pcr,
                        "bias": "BULLISH (PE>CE)" if tot_diff > 0 else ("BEARISH (CE>PE)" if tot_diff < 0 else "NEUTRAL"),
                    })
                wb_a.close()
            except Exception:
                pass
        trend_summary = classify_oi_trends(rows_from_arch)
        return {
            "ok": True,
            "workbook_name": os.path.basename(wb_path) if wb_path else archive_filename(target_dt),
            "last_saved_ist": "Archive Loaded" if rows_from_arch else "Waiting for first tick",
            "interval_label": "5 Minutes (300s)",
            "share_urls": share_urls,
            "primary_lan_url": share_urls[0],
            "gsheets": gs_status,
            "today_date": today_sh,
            "today_xlsx": archive_filename(today_dt),
            "archives": archives,
            "sheets": available_sheets,
            "selected_sheet": target_sh,
            "latest": rows_from_arch[-1] if rows_from_arch else None,
            "trend_summary": trend_summary,
            "oi_walls": oi_walls,
            "spot_fusion": run_dominant_fusion(target_dt, rows_from_arch, force_spot_refresh=force_spot_refresh, oi_walls=oi_walls),
            "expiry": "",
            "rows": rows_from_arch,
        }

    wb = openpyxl.load_workbook(wb_path, read_only=True, data_only=True)
    rows_out: list[dict] = []
    csv_latest = None
    try:
        if target_sh in wb.sheetnames:
            ws = wb[target_sh]
            for idx, r in enumerate(ws.iter_rows(values_only=True), start=1):
                if idx <= 2 or not r or r[1] is None or r[2] is None or r[3] is None:
                    continue
                ce = int(round(_num(r[2])))
                pe = int(round(_num(r[3])))
                tot_diff = pe - ce
                pcr = round(pe / ce, 3) if ce > 0 else 0.0
                rows_out.append({
                    "time": str(r[1]),
                    "spot": round(_num(r[6]), 2) if len(r) > 6 else 0.0,
                    "ce_oi": ce,
                    "pe_oi": pe,
                    "total_diff": tot_diff,
                    "diff_k": round(tot_diff / 1000.0, 2),
                    "pcr": pcr,
                    "bias": "BULLISH (PE>CE)" if tot_diff > 0 else ("BEARISH (CE>PE)" if tot_diff < 0 else "NEUTRAL"),
                })
        elif is_today and "Live_OI" in wb.sheetnames:
            # Strict today filter even if reading Live_OI fallback
            ws = wb["Live_OI"]
            for idx, r in enumerate(ws.iter_rows(values_only=True), start=1):
                if idx == 1 or not r or r[0] is None or r[2] is None or r[3] is None:
                    continue
                t_raw = str(r[0])
                if not t_raw.startswith(today_prefix):
                    continue
                ce = int(round(_num(r[2])))
                pe = int(round(_num(r[3])))
                tot_diff = pe - ce
                pcr = round(pe / ce, 3) if ce > 0 else 0.0
                rows_out.append({
                    "time": t_raw.replace(today_prefix, ""),
                    "spot": round(_num(r[1]), 2),
                    "ce_oi": ce,
                    "pe_oi": pe,
                    "total_diff": tot_diff,
                    "diff_k": round(tot_diff / 1000.0, 2),
                    "pcr": pcr,
                    "bias": "BULLISH (PE>CE)" if tot_diff > 0 else ("BEARISH (CE>PE)" if tot_diff < 0 else "NEUTRAL"),
                })

        if not rows_out:
            arch_path = os.path.join(ARCHIVE_DIR, archive_filename(target_dt))
            if os.path.exists(arch_path):
                wb_a = openpyxl.load_workbook(arch_path, read_only=True, data_only=True)
                ws_a = wb_a[wb_a.sheetnames[0]]
                for idx, r in enumerate(ws_a.iter_rows(values_only=True), start=1):
                    if idx <= 2 or not r or r[0] is None or r[2] is None or r[3] is None:
                        continue
                    ce = int(round(_num(r[2])))
                    pe = int(round(_num(r[3])))
                    tot_diff = pe - ce
                    pcr = round(pe / ce, 3) if ce > 0 else 0.0
                    rows_out.append({
                        "time": str(r[0]),
                        "spot": round(_num(r[1]), 2),
                        "ce_oi": ce,
                        "pe_oi": pe,
                        "total_diff": tot_diff,
                        "diff_k": round(tot_diff / 1000.0, 2),
                        "pcr": pcr,
                        "bias": "BULLISH (PE>CE)" if tot_diff > 0 else ("BEARISH (CE>PE)" if tot_diff < 0 else "NEUTRAL"),
                    })
                wb_a.close()

        # Read latest CSV row for target_iso
        if os.path.exists(tracker.BACKUP_CSV):
            try:
                with open(tracker.BACKUP_CSV, "r", encoding="utf-8") as cf:
                    for c_row in csv.DictReader(cf):
                        dt_s = str(c_row.get("DateTime_IST", ""))
                        if dt_s.startswith(target_iso):
                            csv_latest = {
                                "time": dt_s[11:16] if len(dt_s) >= 16 else dt_s,
                                "symbol": c_row.get("Symbol", "NIFTY"),
                                "expiry": c_row.get("Expiry", ""),
                                "spot": round(_num(c_row.get("Spot")), 2),
                                "ce_oi": int(round(_num(c_row.get("Total_CE_OI")))),
                                "pe_oi": int(round(_num(c_row.get("Total_PE_OI")))),
                                "total_diff": int(round(_num(c_row.get("Total_Diff_PE_minus_CE")))),
                            }
            except Exception:
                pass
    finally:
        wb.close()

    trend_summary = classify_oi_trends(rows_out)
    spot_fusion = run_dominant_fusion(target_dt, rows_out, force_spot_refresh=force_spot_refresh, oi_walls=oi_walls)

    latest = rows_out[-1] if rows_out else None
    if not latest and csv_latest:
        td = csv_latest["total_diff"]
        ce = csv_latest["ce_oi"]
        pe = csv_latest["pe_oi"]
        latest = {
            "time": csv_latest["time"],
            "spot": csv_latest["spot"],
            "ce_oi": ce,
            "pe_oi": pe,
            "total_diff": td,
            "diff_k": round(td / 1000.0, 2),
            "pcr": round(pe / ce, 3) if ce > 0 else 0.0,
            "bias": "BULLISH (PE>CE)" if td > 0 else ("BEARISH (CE>PE)" if td < 0 else "NEUTRAL"),
            "trend": trend_summary["current_trend"],
        }

    mtime_str = datetime.datetime.fromtimestamp(os.path.getmtime(wb_path)).strftime("%d-%b-%Y %H:%M:%S")
    return {
        "ok": True,
        "workbook_name": os.path.basename(wb_path),
        "last_saved_ist": mtime_str,
        "interval_label": "5 Minutes (300s)",
        "share_urls": share_urls,
        "primary_lan_url": share_urls[0],
        "gsheets": gs_status,
        "today_date": today_sh,
        "today_xlsx": archive_filename(today_dt),
        "archives": archives,
        "sheets": available_sheets,
        "selected_sheet": target_sh,
        "latest": latest,
        "trend_summary": trend_summary,
        "oi_walls": oi_walls,
        "spot_fusion": spot_fusion,
        "expiry": csv_latest.get("expiry", "") if csv_latest else "",
        "rows": rows_out,
    }


@app.get("/")
def root():
    return FileResponse(os.path.join(STATIC_DIR, "index.html"))


@app.get("/api/oi")
def api_oi(sheet: str = Query(""), refresh_spot: int = Query(0)):
    return JSONResponse(content=read_sheet_payload(sheet, force_spot_refresh=bool(refresh_spot)))


@app.get("/api/backtest")
def api_backtest(refresh: int = Query(0)):
    return JSONResponse(content=run_nse_1month_backtest(force_refresh=bool(refresh)))


@app.get("/api/archives")
def api_archives():
    wb_path = active_workbook_path()
    if wb_path and os.path.exists(wb_path) and not list_archives(ARCHIVE_DIR):
        sync_archive_from_monthly(wb_path, ARCHIVE_DIR)
    return JSONResponse(content={"ok": True, "archive_dir": ARCHIVE_DIR, "archives": list_archives(ARCHIVE_DIR)})


@app.post("/api/refresh_live")
def api_refresh_live(symbol: str = Query("NIFTY")):
    global _last_refresh_ts
    with _refresh_lock:
        now = time.time()
        if now - _last_refresh_ts < 15.0:
            return JSONResponse(status_code=429, content={"ok": False, "error": "Wait 15s between manual NSE pulls."})
        try:
            sess = tracker.get_nse_session()
            snap, _, used_path = tracker.update_once(symbol, None, sess, headless=False)
            from dominant_fusion import fetch_nifty_5m_spot_with_volume
            fetch_nifty_5m_spot_with_volume(force=True)
            _last_refresh_ts = time.time()
            return JSONResponse(content={
                "ok": True,
                "workbook": os.path.basename(used_path),
                "time": snap["nse_dt"].strftime("%Y-%m-%d %H:%M"),
                "total_diff": snap["total_diff"],
            })
        except Exception as exc:
            return JSONResponse(status_code=500, content={"ok": False, "error": str(exc)})


@app.get("/api/download/xlsx")
def download_xlsx(file: str = Query("today")):
    today_dt = datetime.datetime.now(IST).date()
    wb_path = active_workbook_path()
    if file == "monthly":
        if not wb_path or not os.path.exists(wb_path):
            return JSONResponse(status_code=404, content={"error": "Monthly workbook not found"})
        return FileResponse(wb_path, filename=os.path.basename(wb_path), media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

    if file in ("", "today"):
        day_rows = extract_date_rows_from_workbook(wb_path or "", today_dt) if wb_path else []
        out_path = save_day_workbook(day_rows, today_dt, ARCHIVE_DIR, symbol="NIFTY")
        return FileResponse(
            out_path,
            filename=os.path.basename(out_path),
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

    if "/" in file or "\\" in file or ".." in file:
        return JSONResponse(status_code=400, content={"error": "Invalid archive filename"})
    safe_name = os.path.basename(file)
    if not re.match(r"^[A-Za-z0-9_.-]+\.xlsx$", safe_name) or safe_name.startswith("."):
        return JSONResponse(status_code=400, content={"error": "Invalid archive filename"})
    target = os.path.join(ARCHIVE_DIR, safe_name)
    if not os.path.exists(target):
        return JSONResponse(status_code=404, content={"error": f"Archive {safe_name} not found"})
    return FileResponse(
        target,
        filename=safe_name,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


@app.get("/api/download/csv")
def download_csv(day: str = Query("today")):
    if not os.path.exists(tracker.BACKUP_CSV):
        return JSONResponse(status_code=404, content={"error": "CSV backup not found yet"})
    if day == "all":
        return FileResponse(tracker.BACKUP_CSV, filename="live_oi_backup.csv", media_type="text/csv")

    today_dt = datetime.datetime.now(IST).date()
    today_iso = today_dt.strftime("%Y-%m-%d")
    buf = io.StringIO()
    writer = csv.writer(buf)
    writer.writerow(["DateTime_IST", "Symbol", "Expiry", "Spot", "Total_CE_OI", "Total_PE_OI", "Total_Diff_PE_minus_CE", "CE_OI_Chg", "PE_OI_Chg"])
    with open(tracker.BACKUP_CSV, "r", encoding="utf-8") as cf:
        for r in csv.DictReader(cf):
            if str(r.get("DateTime_IST", "")).startswith(today_iso):
                writer.writerow([
                    r.get("DateTime_IST", ""),
                    r.get("Symbol", "NIFTY"),
                    r.get("Expiry", ""),
                    r.get("Spot", ""),
                    r.get("Total_CE_OI", ""),
                    r.get("Total_PE_OI", ""),
                    r.get("Total_Diff_PE_minus_CE", ""),
                    r.get("CE_OI_Chg", ""),
                    r.get("PE_OI_Chg", ""),
                ])
    return Response(
        content=buf.getvalue(),
        media_type="text/csv",
        headers={"Content-Disposition": f'attachment; filename="NIFTY_OI_{today_iso}.csv"'},
    )


if __name__ == "__main__":
    ips = detect_lan_ips()
    print("=" * 64)
    print(f"NSE 5-Min Diff (K) Multi-Device Viewer running on Port {PORT}")
    print(f"  Local URL : http://127.0.0.1:{PORT}")
    for ip in ips:
        print(f"  Share URL : http://{ip}:{PORT}   (Open on phone / other laptop on same Wi-Fi)")
    print("=" * 64)
    uvicorn.run(app, host="0.0.0.0", port=PORT, log_level="warning")
