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

from fastapi import Body, FastAPI, Query, Request
from fastapi.middleware.cors import CORSMiddleware
from fastapi.middleware.gzip import GZipMiddleware
from fastapi.responses import FileResponse, HTMLResponse, JSONResponse, Response
from fastapi.staticfiles import StaticFiles
import hmac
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
import auth_store  # noqa: E402
from dominant_fusion import run_dominant_fusion  # noqa: E402
from gsheets_sync import get_gsheets_status  # noqa: E402
from groww_live import (  # noqa: E402
    clear_groww_config,
    fetch_live_nifty_tick,
    generate_groww_token,
    get_groww_status,
    load_groww_config,
    save_groww_config,
)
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

AUTH_ENABLED = os.environ.get("OI_REQUIRE_AUTH", "1" if os.environ.get("RENDER") else "0").strip() == "1"
SESSION_COOKIE = "oi_session"
auth_store.ensure_auth_initialized()


def _current_user(request: Request) -> dict | None:
    if not AUTH_ENABLED:
        return {"username": "local-admin", "role": "admin", "active": True, "local_bypass": True}
    return auth_store.get_session_user(request.cookies.get(SESSION_COOKIE))


def _is_valid_cron_request(request: Request) -> bool:
    cron_key = os.environ.get("OI_CRON_KEY", "").strip()
    if not cron_key or request.url.path != "/api/refresh_live":
        return False
    supplied = (request.headers.get("X-Cron-Key") or request.query_params.get("key") or "").strip()
    return bool(supplied) and hmac.compare_digest(supplied, cron_key)


@app.middleware("http")
async def _auth_guard(request: Request, call_next):
    path = request.url.path
    if not AUTH_ENABLED or path in ("/api/auth/login", "/api/auth/logout", "/api/auth/me"):
        return await call_next(request)
    if _is_valid_cron_request(request):
        return await call_next(request)
    user = _current_user(request)
    if path == "/" and not user:
        return HTMLResponse(content=auth_store.LOGIN_PAGE_HTML, status_code=200)
    if not user:
        return JSONResponse(status_code=401, content={"ok": False, "error": "Authentication required."})
    if path.startswith("/api/admin/") and user.get("role") != "admin":
        return JSONResponse(status_code=403, content={"ok": False, "error": "Admin access required."})
    return await call_next(request)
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


def _compute_next_day_context(
    target_dt: datetime.date,
    target_sh: str,
    rows_out: list[dict],
    wb_path: str | None,
    available_sheets: list[str],
    date_map: dict[str, datetime.date],
    oi_walls: dict,
    expiry_str: str = "",
) -> dict:
    """Honest, probabilistic EOD positioning summary & next-session context (no fake predictions)."""
    if not rows_out:
        return {"ok": False, "reason": "No OI rows for selected date yet."}

    last = rows_out[-1]
    spot_close = round(float(last.get("spot") or 0.0), 2)
    diff_k = round(float(last.get("diff_k") or 0.0), 2)
    pcr = round(float(last.get("pcr") or 0.0), 3)
    diffs = [float(r.get("diff_k") or 0.0) for r in rows_out]
    min_diff_k = round(min(diffs), 2) if diffs else diff_k
    max_diff_k = round(max(diffs), 2) if diffs else diff_k
    spots = [float(r.get("spot") or 0.0) for r in rows_out if float(r.get("spot") or 0.0) > 0]
    day_high = round(max(spots), 2) if spots else spot_close
    day_low = round(min(spots), 2) if spots else spot_close

    # Look up previous trading day closing spot & Diff(K)
    prev_sh = ""
    prev_diff_k = None
    prev_spot = None
    prev_dt_candidates = sorted([(d, s) for s, d in date_map.items() if d < target_dt], key=lambda x: x[0], reverse=True)
    for pd, psh in prev_dt_candidates:
        # 1. Try monthly workbook sheet
        p_rows_found = None
        if wb_path and os.path.exists(wb_path):
            try:
                wb_p = openpyxl.load_workbook(wb_path, read_only=True, data_only=True)
                if psh in wb_p.sheetnames:
                    ws_p = wb_p[psh]
                    last_valid = None
                    for idx, rr in enumerate(ws_p.iter_rows(values_only=True), start=1):
                        if idx > 2 and rr and rr[1] is not None and rr[2] is not None and rr[3] is not None:
                            last_valid = rr
                    if last_valid:
                        ce_p = _num(last_valid[2])
                        pe_p = _num(last_valid[3])
                        sp_p = _num(last_valid[6]) if len(last_valid) > 6 else 0.0
                        p_rows_found = (round((pe_p - ce_p) / 1000.0, 2), round(sp_p, 2))
                wb_p.close()
            except Exception:
                pass
        # 2. Fallback to daily_archive xlsx
        if not p_rows_found:
            arch_p = os.path.join(ARCHIVE_DIR, archive_filename(pd))
            if os.path.exists(arch_p):
                try:
                    wb_ap = openpyxl.load_workbook(arch_p, read_only=True, data_only=True)
                    ws_ap = wb_ap[wb_ap.sheetnames[0]]
                    last_valid = None
                    for idx, rr in enumerate(ws_ap.iter_rows(values_only=True), start=1):
                        if idx > 2 and rr and rr[0] is not None and rr[2] is not None and rr[3] is not None:
                            last_valid = rr
                    if last_valid:
                        ce_p = _num(last_valid[2])
                        pe_p = _num(last_valid[3])
                        sp_p = _num(last_valid[1])
                        p_rows_found = (round((pe_p - ce_p) / 1000.0, 2), round(sp_p, 2))
                    wb_ap.close()
                except Exception:
                    pass
        if p_rows_found:
            prev_sh = psh
            prev_diff_k, prev_spot = p_rows_found
            break

    delta_diff_k = round(diff_k - prev_diff_k, 2) if prev_diff_k is not None else None
    delta_spot = round(spot_close - prev_spot, 2) if (prev_spot is not None and prev_spot > 0) else None

    if delta_diff_k is None:
        flow_label = "No Prior Day Data"
        flow_tone = "neutral"
    elif delta_diff_k >= 250:
        flow_label = f"Improving ({delta_diff_k:+.2f}K · PE Writing / CE Covering)"
        flow_tone = "bull"
    elif delta_diff_k <= -250:
        flow_label = f"Weakening ({delta_diff_k:+.2f}K · CE Writing Pressure)"
        flow_tone = "bear"
    else:
        flow_label = f"Flat / Balanced ({delta_diff_k:+.2f}K)"
        flow_tone = "chop"

    # PCR Zone (matches nse_backtest.py squeeze thresholds!)
    if pcr <= 0.72:
        pcr_zone = "OVERSOLD"
        pcr_tone = "chop"
        pcr_note = "PCR ≤ 0.72 · Crowded bearish — short-covering bounce risk"
    elif pcr >= 1.25:
        pcr_zone = "OVERBOUGHT"
        pcr_tone = "chop"
        pcr_note = "PCR ≥ 1.25 · Crowded bullish — pullback / profit-taking risk"
    else:
        pcr_zone = "NEUTRAL"
        pcr_tone = "neutral"
        pcr_note = "Balanced positioning (0.72–1.25)"

    # Expiry-Day Detection
    exp_clean = str(expiry_str or oi_walls.get("expiry") or "").strip()
    is_expiry_day = False
    if exp_clean:
        try:
            exp_dt = datetime.datetime.strptime(exp_clean, "%d-%b-%Y").date()
            is_expiry_day = (exp_dt == target_dt)
        except Exception:
            is_expiry_day = (exp_clean == target_sh)

    # OI Wall Range
    pe_wall = float(oi_walls.get("max_pe_strike") or 0.0)
    ce_wall = float(oi_walls.get("max_ce_strike") or 0.0)
    wall_src = "Live Session" if oi_walls.get("date_iso") == target_dt.strftime("%Y-%m-%d") else "Prev-Day BhavCopy"

    # Conditional Actionable Bias (no fake directional guarantees)
    if is_expiry_day:
        headline = "EXPIRY RESET — DO NOT CARRY OVERNIGHT"
        headline_tone = "chop"
        watch_plan = (
            f"Contract {exp_clean} expired today. Tomorrow opens a fresh weekly expiry — "
            f"ignore closing Diff ({diff_k:+.2f}K) and watch 09:15–09:45 IST live Diff(K) slope "
            f"plus Spot break above {day_high:,.2f} or below {day_low:,.2f}."
        )
    elif pcr <= 0.72 and delta_diff_k is not None and delta_diff_k > 0:
        headline = "SHORT-COVERING WATCH (MEAN-REVERSION)"
        headline_tone = "bull"
        watch_plan = (
            f"Crowded shorts (PCR {pcr:.2f}) with improving flow ({delta_diff_k:+.2f}K). "
            f"Bullish confirmation only if Spot holds above {day_high:,.2f} with rising Diff(K); "
            f"bearish continuation if {day_low:,.2f} breaks."
        )
    elif pcr >= 1.25 and delta_diff_k is not None and delta_diff_k < 0:
        headline = "LONG-UNWINDING WATCH (PULLBACK)"
        headline_tone = "bear"
        watch_plan = (
            f"Crowded longs (PCR {pcr:.2f}) with weakening flow ({delta_diff_k:+.2f}K). "
            f"Watch break below {day_low:,.2f} with falling Diff(K); reclaim of {day_high:,.2f} cancels."
        )
    elif delta_diff_k is not None and delta_diff_k <= -350:
        headline = "BEARISH FLOW MOMENTUM (WAIT FOR OPEN)"
        headline_tone = "bear"
        watch_plan = (
            f"CE writing expanded {delta_diff_k:+.2f}K vs {prev_sh}. "
            f"Confirm below {day_low:,.2f} in first 15–30 min; avoid chasing shorts if PCR ≤ 0.72."
        )
    elif delta_diff_k is not None and delta_diff_k >= 350:
        headline = "BULLISH FLOW MOMENTUM (WAIT FOR OPEN)"
        headline_tone = "bull"
        watch_plan = (
            f"PE writing / CE covering expanded {delta_diff_k:+.2f}K vs {prev_sh}. "
            f"Confirm above {day_high:,.2f} in first 15–30 min; watch fresh OI walls."
        )
    else:
        headline = "NEUTRAL / RANGE-BOUND WATCH"
        headline_tone = "chop"
        watch_plan = (
            f"Mixed/flat positioning. Wait for 09:15–09:45 IST live Diff(K) slope and "
            f"Spot break outside {day_low:,.2f} – {day_high:,.2f}."
        )

    return {
        "ok": True,
        "date": target_sh,
        "spot_close": spot_close,
        "day_high": day_high,
        "day_low": day_low,
        "diff_k": diff_k,
        "min_diff_k": min_diff_k,
        "max_diff_k": max_diff_k,
        "pcr": pcr,
        "pcr_zone": pcr_zone,
        "pcr_tone": pcr_tone,
        "pcr_note": pcr_note,
        "prev_date": prev_sh,
        "prev_diff_k": prev_diff_k,
        "delta_diff_k": delta_diff_k,
        "delta_spot": delta_spot,
        "flow_label": flow_label,
        "flow_tone": flow_tone,
        "pe_wall": pe_wall,
        "ce_wall": ce_wall,
        "wall_source": wall_src,
        "expiry": exp_clean,
        "is_expiry_day": is_expiry_day,
        "headline": headline,
        "headline_tone": headline_tone,
        "watch_plan": watch_plan,
        "disclaimer": "Conditional context only — not a guaranteed next-day prediction.",
    }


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
    if selected_sheet and selected_sheet in date_map:
        target_sh = selected_sheet
    else:
        # On weekends/pre-market when today has no rows, default to the latest date with saved data
        non_empty_dates = [k for k in available_sheets if k != today_sh]
        target_sh = today_sh
        if non_empty_dates:
            today_has_data = False
            if wb_path and os.path.exists(wb_path):
                try:
                    wb_chk = openpyxl.load_workbook(wb_path, read_only=True, data_only=True)
                    if today_sh in wb_chk.sheetnames:
                        for i_r, rr in enumerate(wb_chk[today_sh].iter_rows(values_only=True), start=1):
                            if i_r > 2 and rr and rr[1] is not None and rr[2] is not None:
                                today_has_data = True
                                break
                    wb_chk.close()
                except Exception:
                    pass
            if not today_has_data:
                arch_today = os.path.join(ARCHIVE_DIR, archive_filename(today_dt))
                if os.path.exists(arch_today):
                    try:
                        wb_at = openpyxl.load_workbook(arch_today, read_only=True, data_only=True)
                        ws_at = wb_at[wb_at.sheetnames[0]]
                        for i_r, rr in enumerate(ws_at.iter_rows(values_only=True), start=1):
                            if i_r > 2 and rr and rr[0] is not None and rr[2] is not None:
                                today_has_data = True
                                break
                        wb_at.close()
                    except Exception:
                        pass
            if not today_has_data:
                target_sh = non_empty_dates[0]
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
        exp_arch = str(oi_walls.get("expiry") or "")
        next_day_ctx = _compute_next_day_context(target_dt, target_sh, rows_from_arch, None, available_sheets, date_map, oi_walls, expiry_str=exp_arch)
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
            "next_day_context": next_day_ctx,
            "spot_fusion": run_dominant_fusion(target_dt, rows_from_arch, force_spot_refresh=force_spot_refresh, oi_walls=oi_walls),
            "expiry": exp_arch,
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

    exp_val = csv_latest.get("expiry", "") if csv_latest else str(oi_walls.get("expiry") or "")
    next_day_ctx = _compute_next_day_context(target_dt, target_sh, rows_out, wb_path, available_sheets, date_map, oi_walls, expiry_str=exp_val)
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
        "next_day_context": next_day_ctx,
        "spot_fusion": spot_fusion,
        "expiry": exp_val,
        "rows": rows_out,
    }


@app.get("/")
def root():
    return FileResponse(os.path.join(STATIC_DIR, "index.html"))


@app.post("/api/auth/login")
def api_auth_login(request: Request, payload: dict = Body(default={})):
    uname = str(payload.get("username") or "").strip()
    pw = str(payload.get("password") or "")
    remember = bool(payload.get("remember", True))
    token, user, err = auth_store.authenticate_and_create_session(uname, pw, remember=remember)
    if not token:
        return JSONResponse(status_code=401, content={"ok": False, "error": err})
    resp = JSONResponse(content={"ok": True, "user": user})
    is_https = request.url.scheme == "https" or request.headers.get("x-forwarded-proto") == "https"
    cookie_kwargs = dict(
        key=SESSION_COOKIE,
        value=token,
        httponly=True,
        samesite="lax",
        secure=is_https,
        path="/",
    )
    if remember:
        cookie_kwargs["max_age"] = auth_store.SESSION_TTL_SEC
    resp.set_cookie(**cookie_kwargs)
    return resp


@app.post("/api/auth/logout")
def api_auth_logout(request: Request):
    auth_store.logout_session(request.cookies.get(SESSION_COOKIE))
    resp = JSONResponse(content={"ok": True})
    resp.delete_cookie(key=SESSION_COOKIE, path="/")
    return resp


@app.get("/api/auth/me")
def api_auth_me(request: Request):
    user = _current_user(request)
    return JSONResponse(content={"ok": True, "auth_enabled": AUTH_ENABLED, "authenticated": bool(user), "user": user})


@app.get("/api/admin/users")
def api_admin_list_users():
    return JSONResponse(content={"ok": True, "users": auth_store.list_users(), "persistence": auth_store.get_persistence_status()})


@app.get("/api/admin/users/backup")
def api_admin_export_users():
    return JSONResponse(content={"ok": True, **auth_store.export_users_backup()})


@app.post("/api/admin/users/restore")
def api_admin_restore_users(payload: dict = Body(default={})):
    try:
        raw_users = payload.get("users")
        if isinstance(raw_users, str):
            import json as _json
            raw_users = _json.loads(raw_users)
        if not isinstance(raw_users, dict) and isinstance(payload, dict) and any(isinstance(v, dict) and "password_hash" in v for v in payload.values()):
            raw_users = payload
        users = auth_store.import_users_backup(raw_users, replace=bool(payload.get("replace", False)))
        return JSONResponse(content={"ok": True, "users": users, "persistence": auth_store.get_persistence_status()})
    except Exception as exc:
        return JSONResponse(status_code=400, content={"ok": False, "error": str(exc)})


@app.post("/api/admin/users")
def api_admin_create_user(payload: dict = Body(default={})):
    try:
        u = auth_store.create_user(
            username=str(payload.get("username") or ""),
            password=str(payload.get("password") or ""),
            role=str(payload.get("role") or "user"),
            active=bool(payload.get("active", True)),
        )
        return JSONResponse(content={"ok": True, "user": u, "users": auth_store.list_users()})
    except Exception as exc:
        return JSONResponse(status_code=400, content={"ok": False, "error": str(exc)})


@app.patch("/api/admin/users/{username}")
def api_admin_update_user(username: str, request: Request, payload: dict = Body(default={})):
    try:
        me = _current_user(request) or {}
        u = auth_store.update_user_access(
            username=username,
            active=payload.get("active") if "active" in payload else None,
            role=payload.get("role") if "role" in payload else None,
            actor=str(me.get("username") or ""),
        )
        return JSONResponse(content={"ok": True, "user": u, "users": auth_store.list_users()})
    except KeyError as exc:
        return JSONResponse(status_code=404, content={"ok": False, "error": str(exc)})
    except Exception as exc:
        return JSONResponse(status_code=400, content={"ok": False, "error": str(exc)})


@app.post("/api/admin/users/{username}/password")
def api_admin_reset_password(username: str, payload: dict = Body(default={})):
    try:
        auth_store.reset_user_password(username=username, new_password=str(payload.get("password") or ""))
        return JSONResponse(content={"ok": True, "users": auth_store.list_users()})
    except KeyError as exc:
        return JSONResponse(status_code=404, content={"ok": False, "error": str(exc)})
    except Exception as exc:
        return JSONResponse(status_code=400, content={"ok": False, "error": str(exc)})


@app.delete("/api/admin/users/{username}")
def api_admin_delete_user(username: str):
    try:
        auth_store.delete_user(username=username)
        return JSONResponse(content={"ok": True, "users": auth_store.list_users()})
    except KeyError as exc:
        return JSONResponse(status_code=404, content={"ok": False, "error": str(exc)})
    except Exception as exc:
        return JSONResponse(status_code=400, content={"ok": False, "error": str(exc)})


@app.get("/api/oi")
def api_oi(sheet: str = Query(""), refresh_spot: int = Query(0)):
    return JSONResponse(content=read_sheet_payload(sheet, force_spot_refresh=bool(refresh_spot)))


@app.get("/api/backtest")
def api_backtest(refresh: int = Query(0)):
    return JSONResponse(content=run_nse_1month_backtest(force_refresh=bool(refresh)))


@app.get("/api/live_tick")
def api_live_tick(force: int = Query(0)):
    return JSONResponse(content=fetch_live_nifty_tick(force=bool(force)))


@app.get("/api/groww/status")
def api_groww_status():
    return JSONResponse(content=get_groww_status())


@app.post("/api/groww/connect")
def api_groww_connect(payload: dict = Body(default={})):
    api_key = str(payload.get("api_key") or "").strip()
    api_secret = str(payload.get("api_secret") or "").strip()
    access_token = str(payload.get("access_token") or "").strip()
    try:
        if not access_token:
            access_token = generate_groww_token(api_key, api_secret)
        cfg = {
            "api_key": api_key,
            "api_secret": api_secret,
            "access_token": access_token,
            "generated_at": datetime.datetime.now(IST).strftime("%d-%b-%Y %H:%M:%S IST"),
        }
        save_groww_config(cfg)
        tick = fetch_live_nifty_tick(force=True)
        return JSONResponse(content={
            "ok": True,
            "status": get_groww_status(),
            "tick": tick,
        })
    except Exception as exc:
        return JSONResponse(status_code=400, content={"ok": False, "error": str(exc)})


@app.post("/api/groww/disconnect")
def api_groww_disconnect():
    clear_groww_config()
    return JSONResponse(content={"ok": True, "status": get_groww_status()})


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
        existing_today = os.path.join(ARCHIVE_DIR, archive_filename(today_dt))
        day_rows = extract_date_rows_from_workbook(wb_path or "", today_dt) if (wb_path and os.path.exists(wb_path)) else []
        if day_rows:
            out_path = save_day_workbook(day_rows, today_dt, ARCHIVE_DIR, symbol="NIFTY")
        elif os.path.exists(existing_today):
            # CRITICAL: Never overwrite a live cloud-recorded archive with empty rows when no monthly workbook exists!
            out_path = existing_today
        else:
            return JSONResponse(status_code=404, content={"error": "No OI data recorded for today yet."})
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
