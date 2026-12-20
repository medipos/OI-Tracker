"""100% NSE-Only 1-Month Backtest Engine (Official NSE Indices History + F&O BhavCopy + Recorded Live Archives)."""
from __future__ import annotations

import csv
import datetime
import glob
import io
import json
import math
import os
import threading
import time
import zipfile

import openpyxl
import requests
import truststore

from daily_archive import IST, classify_oi_trends, _num
from dominant_fusion import run_dominant_fusion

truststore.inject_into_ssl()

HERE = os.path.dirname(os.path.abspath(__file__))
ARCHIVE_DIR = os.path.join(HERE, "daily_archive")
BHAV_CACHE_FILE = os.path.join(HERE, "nse_bhav_cache.json")
RESULT_CACHE_TTL_SEC = 1800.0

NSE_HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36",
    "Accept": "*/*",
    "Accept-Language": "en-US,en;q=0.9",
    "Referer": "https://www.nseindia.com/",
}

_BT_LOCK = threading.Lock()
_BT_CACHE: dict[str, object] = {"ts": 0.0, "payload": None}


def _load_bhav_cache() -> dict:
    if not os.path.exists(BHAV_CACHE_FILE):
        return {}
    try:
        with open(BHAV_CACHE_FILE, "r", encoding="utf-8") as f:
            data = json.load(f)
            return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def _save_bhav_cache(cache: dict) -> None:
    tmp = BHAV_CACHE_FILE + ".tmp"
    try:
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(cache, f, indent=2)
        os.replace(tmp, BHAV_CACHE_FILE)
    except Exception:
        pass


def _get_nse_session() -> requests.Session:
    s = requests.Session()
    try:
        s.get("https://www.nseindia.com", headers=NSE_HEADERS, timeout=(4, 6))
    except Exception:
        pass
    return s


def _fetch_nse_index_history(session: requests.Session, start_dt: datetime.date, end_dt: datetime.date) -> list[dict]:
    """Fetches official NSE NIFTY 50 daily OHLC from historicalOR/indicesHistory."""
    url = (
        "https://www.nseindia.com/api/historicalOR/indicesHistory"
        f"?indexType=NIFTY%2050&from={start_dt:%d-%m-%Y}&to={end_dt:%d-%m-%Y}"
    )
    r = session.get(url, headers=NSE_HEADERS, timeout=(5, 8))
    r.raise_for_status()
    rows = (r.json() or {}).get("data") or []
    parsed: list[dict] = []
    seen = set()
    for row in rows:
        ts_str = row.get("EOD_TIMESTAMP")
        if not ts_str:
            continue
        try:
            d_obj = datetime.datetime.strptime(ts_str, "%d-%b-%Y").date()
        except Exception:
            continue
        iso = d_obj.isoformat()
        if iso in seen:
            continue
        seen.add(iso)
        parsed.append({
            "date": d_obj,
            "date_iso": iso,
            "date_str": d_obj.strftime("%d-%b-%Y"),
            "open": round(float(row.get("EOD_OPEN_INDEX_VAL") or 0.0), 2),
            "high": round(float(row.get("EOD_HIGH_INDEX_VAL") or 0.0), 2),
            "low": round(float(row.get("EOD_LOW_INDEX_VAL") or 0.0), 2),
            "close": round(float(row.get("EOD_CLOSE_INDEX_VAL") or 0.0), 2),
        })
    parsed.sort(key=lambda x: x["date"])
    return parsed


def _parse_bhavcopy_zip(raw_bytes: bytes) -> dict | None:
    """Parses one official NSE F&O BhavCopy CSV zip for NIFTY Option Chain + Futures OI."""
    with zipfile.ZipFile(io.BytesIO(raw_bytes)) as zf:
        if not zf.namelist():
            return None
        with zf.open(zf.namelist()[0]) as f:
            rdr = csv.DictReader(io.TextIOWrapper(f, encoding="utf-8", errors="replace"))
            near_exp: str | None = None
            opt_rows: list[tuple[str, str, float, float, float, float]] = []
            fut_best: tuple[str, float, float, float, float] | None = None

            for cr in rdr:
                if cr.get("TckrSymb") != "NIFTY":
                    continue
                inst = cr.get("FinInstrmTp")
                exp = str(cr.get("XpryDt") or "")
                lot = _num(cr.get("NewBrdLotQty"), 65.0) or 65.0
                if inst == "IDO":
                    opt_tp = str(cr.get("OptnTp") or "")
                    if opt_tp not in ("CE", "PE") or not exp:
                        continue
                    strike = _num(cr.get("StrkPric"), 0.0)
                    oi_lots = _num(cr.get("OpnIntrst"), 0.0) / lot
                    doi_lots = _num(cr.get("ChngInOpnIntrst"), 0.0) / lot
                    if near_exp is None or exp < near_exp:
                        near_exp = exp
                    opt_rows.append((exp, opt_tp, strike, oi_lots, doi_lots, lot))
                elif inst == "IDF" and exp:
                    fut_cls = _num(cr.get("ClsPric"), 0.0)
                    fut_oi = _num(cr.get("OpnIntrst"), 0.0) / lot
                    fut_doi = _num(cr.get("ChngInOpnIntrst"), 0.0) / lot
                    fut_vol = _num(cr.get("TtlTradgVol"), 0.0)
                    if fut_best is None or exp < fut_best[0]:
                        fut_best = (exp, fut_cls, fut_oi, fut_doi, fut_vol)

    if not opt_rows or not near_exp:
        return None

    ce_near = pe_near = chg_ce_near = chg_pe_near = 0.0
    ce_all = pe_all = chg_ce_all = chg_pe_all = 0.0
    ce_by_strike: dict[float, float] = {}
    pe_by_strike: dict[float, float] = {}

    for exp, opt_tp, strike, oi_lots, doi_lots, _lot in opt_rows:
        if opt_tp == "CE":
            ce_all += oi_lots
            chg_ce_all += doi_lots
        else:
            pe_all += oi_lots
            chg_pe_all += doi_lots

        if exp == near_exp:
            if opt_tp == "CE":
                ce_near += oi_lots
                chg_ce_near += doi_lots
                ce_by_strike[strike] = ce_by_strike.get(strike, 0.0) + oi_lots
            else:
                pe_near += oi_lots
                chg_pe_near += doi_lots
                pe_by_strike[strike] = pe_by_strike.get(strike, 0.0) + oi_lots

    max_ce_strike = max(ce_by_strike, key=lambda k: ce_by_strike[k]) if ce_by_strike else 0.0
    max_pe_strike = max(pe_by_strike, key=lambda k: pe_by_strike[k]) if pe_by_strike else 0.0

    return {
        "source": "NSE_BHAVCOPY",
        "near_exp": near_exp,
        "ce_oi": round(ce_near),
        "pe_oi": round(pe_near),
        "diff_k": round((pe_near - ce_near) / 1000.0, 2),
        "d_diff_k": round((chg_pe_near - chg_ce_near) / 1000.0, 2),
        "pcr": round(pe_near / max(1.0, ce_near), 3),
        "all_diff_k": round((pe_all - ce_all) / 1000.0, 2),
        "all_d_diff_k": round((chg_pe_all - chg_ce_all) / 1000.0, 2),
        "max_ce_strike": round(max_ce_strike, 2),
        "max_pe_strike": round(max_pe_strike, 2),
        "fut_close": round(fut_best[1], 2) if fut_best else 0.0,
        "fut_oi": round(fut_best[2]) if fut_best else 0,
        "fut_doi": round(fut_best[3]) if fut_best else 0,
        "fut_vol": round(fut_best[4]) if fut_best else 0,
    }


def _archive_closing_fallback(d_obj: datetime.date) -> dict | None:
    """Fallback ONLY for latest day if EOD BhavCopy ZIP has not been published yet."""
    fname = os.path.join(ARCHIVE_DIR, f"NIFTY_OI_{d_obj:%Y-%m-%d}.xlsx")
    if not os.path.exists(fname):
        return None
    try:
        wb = openpyxl.load_workbook(fname, read_only=True, data_only=True)
        ws = wb.active
        last_row = None
        for idx, r in enumerate(ws.iter_rows(values_only=True), start=1):
            if idx <= 2 or not r or r[1] is None or r[2] is None or r[3] is None:
                continue
            last_row = r
        wb.close()
        if not last_row:
            return None
        ce = _num(last_row[2])
        pe = _num(last_row[3])
        return {
            "source": "NSE_LIVE_ARCHIVE",
            "near_exp": "",
            "ce_oi": round(ce),
            "pe_oi": round(pe),
            "diff_k": round((pe - ce) / 1000.0, 2),
            "d_diff_k": 0.0,
            "pcr": round(pe / max(1.0, ce), 3),
            "all_diff_k": round((pe - ce) / 1000.0, 2),
            "all_d_diff_k": 0.0,
            "max_ce_strike": 0.0,
            "max_pe_strike": 0.0,
            "fut_close": round(_num(last_row[1 + 0 if False else 1]), 2),
            "fut_oi": 0,
            "fut_doi": 0,
            "fut_vol": 0,
        }
    except Exception:
        return None


def _ema_list(vals: list[float], period: int) -> list[float]:
    if not vals:
        return []
    k = 2.0 / (period + 1.0)
    out = [vals[0]]
    for i in range(1, len(vals)):
        out.append(vals[i] * k + out[-1] * (1.0 - k))
    return out


def _rsi_list(closes: list[float], period: int = 14) -> list[float]:
    n = len(closes)
    if n == 0:
        return []
    gains = [0.0]
    losses = [0.0]
    for i in range(1, n):
        ch = closes[i] - closes[i - 1]
        gains.append(max(0.0, ch))
        losses.append(max(0.0, -ch))
    out = [50.0] * n
    avg_g = 0.0
    avg_l = 0.0
    for i in range(1, n):
        if i <= period:
            avg_g = sum(gains[1 : i + 1]) / i
            avg_l = sum(losses[1 : i + 1]) / i
        else:
            avg_g = (avg_g * (period - 1) + gains[i]) / period
            avg_l = (avg_l * (period - 1) + losses[i]) / period
        if avg_l <= 1e-12:
            out[i] = 100.0 if avg_g > 0 else 50.0
        else:
            rs = avg_g / avg_l
            out[i] = 100.0 - (100.0 / (1.0 + rs))
    return out


def _atr_list(bars: list[dict], period: int = 14) -> list[float]:
    trs: list[float] = []
    for i, b in enumerate(bars):
        hl = b["high"] - b["low"]
        if i == 0:
            trs.append(hl)
        else:
            pc = bars[i - 1]["close"]
            trs.append(max(hl, abs(b["high"] - pc), abs(b["low"] - pc)))
    out: list[float] = []
    acc = 0.0
    for i, tr in enumerate(trs):
        if i < period:
            acc += tr
            out.append(acc / (i + 1))
        else:
            out.append((out[-1] * (period - 1) + tr) / period)
    return out


def _read_archive_rows(xlsx_path: str) -> list[dict]:
    wb = openpyxl.load_workbook(xlsx_path, read_only=True, data_only=True)
    rows: list[dict] = []
    try:
        ws = wb.active
        for idx, r in enumerate(ws.iter_rows(values_only=True), start=1):
            if idx <= 2 or not r or r[0] is None or r[2] is None or r[3] is None:
                continue
            ce = int(round(_num(r[2])))
            pe = int(round(_num(r[3])))
            tot_diff = pe - ce
            rows.append({
                "time": str(r[0]),
                "spot": round(_num(r[1]), 2),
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


def _get_scheduler_health() -> dict:
    """Checks 09:13 IST Mon-Fri auto-collector task status cleanly via fast schtasks query."""
    import subprocess
    res = {"armed": False, "task_name": "NSE_OI_Tracker_0913_MonFri", "next_run": "--", "target_full_days": 20}
    try:
        out = subprocess.check_output(
            ["schtasks", "/query", "/tn", "NSE_OI_Tracker_0913_MonFri", "/fo", "LIST"],
            stderr=subprocess.DEVNULL, text=True, timeout=2,
        )
        status_v = ""
        next_v = "--"
        for line in out.splitlines():
            if ":" not in line:
                continue
            k, v = line.split(":", 1)
            kl = k.strip().lower()
            if kl == "status":
                status_v = v.strip()
            elif kl == "next run time":
                next_v = v.strip()
        if status_v:
            res["armed"] = status_v.lower() in ("ready", "running")
            res["state"] = status_v
            res["next_run"] = next_v
    except Exception:
        pass
    return res


def _run_intraday_nse_archive_backtest(bhav_cache: dict | None = None) -> dict:
    """Backtests recorded NSE Option Chain intraday snapshots in daily_archive/."""
    files = sorted(glob.glob(os.path.join(ARCHIVE_DIR, "NIFTY_OI_*.xlsx")))
    bh_map = bhav_cache or {}
    days_summary: list[dict] = []
    total_oi_calls = 0
    total_oi_wins = 0
    total_oi_pts = 0.0
    full_days = 0
    v93_total_trades = 0
    v93_total_wins = 0
    v93_total_pts = 0.0
    v93_total_tp1 = 0
    v93_total_blocked = 0

    for fp in files:
        base = os.path.basename(fp)
        iso = base.replace("NIFTY_OI_", "").replace(".xlsx", "")
        try:
            d_obj = datetime.datetime.strptime(iso, "%Y-%m-%d").date()
        except Exception:
            continue
        rows = _read_archive_rows(fp)
        if len(rows) < 2:
            continue
        classify_oi_trends(rows)
        spots = [r["spot"] for r in rows if r["spot"] > 0]
        if not spots:
            continue

        # Measure real intraday OI trend accuracy forward-only across recorded ticks:
        # Whenever trend flips to BULLISH or BEARISH (non-choppy), measure Spot change to next non-opposite or EOD
        oi_calls = 0
        oi_wins = 0
        oi_pts = 0.0
        last_dir = 0
        entry_spot = 0.0
        for r in rows:
            tr = str(r.get("trend", "")).upper()
            sp = r["spot"]
            if sp <= 0:
                continue
            d_cur = 1 if "BULL" in tr else (-1 if "BEAR" in tr else 0)
            if d_cur != 0 and d_cur != last_dir:
                if last_dir != 0:
                    pts = (sp - entry_spot) * last_dir
                    oi_calls += 1
                    oi_pts += pts
                    if pts > 0:
                        oi_wins += 1
                last_dir = d_cur
                entry_spot = sp
        if last_dir != 0:
            pts = (spots[-1] - entry_spot) * last_dir
            oi_calls += 1
            oi_pts += pts
            if pts > 0:
                oi_wins += 1

        total_oi_calls += oi_calls
        total_oi_wins += oi_wins
        total_oi_pts += oi_pts

        # On dense intraday sessions (>= 35 continuous NSE ticks), reconstruct pure NSE 5m bars & evaluate TP1/BE + Wall + Trap rules
        v93_signals = 0
        v93_confirmed = 0
        v93_trades = 0
        v93_conf_wins = 0
        v93_conf_pts = 0.0
        v93_tp1_hits = 0
        v93_traps_blocked = 0
        v93_walls_blocked = 0
        if len(rows) >= 35:
            full_days += 1
            buckets: dict[int, list[float]] = {}
            for r in rows:
                try:
                    hh, mm = map(int, r["time"].split(":")[:2])
                    b_min = ((hh * 60 + mm) // 5) * 5
                    if (9 * 60 + 15) <= b_min <= (15 * 60 + 30) and r["spot"] > 0:
                        buckets.setdefault(b_min, []).append(r["spot"])
                except Exception:
                    continue
            if len(buckets) >= 15:
                nse_bars = []
                for b_min in sorted(buckets.keys()):
                    pts_l = buckets[b_min]
                    t_str = f"{b_min // 60:02d}:{b_min % 60:02d}"
                    nse_bars.append({
                        "dt": datetime.datetime.combine(d_obj, datetime.time(b_min // 60, b_min % 60), tzinfo=IST),
                        "date_iso": iso,
                        "time": t_str,
                        "open": pts_l[0],
                        "high": max(pts_l),
                        "low": min(pts_l),
                        "close": pts_l[-1],
                        "volume": max(1.0, (max(pts_l) - min(pts_l)) * 100.0),
                    })
                prev_keys = [k for k in sorted(bh_map.keys()) if k < iso]
                day_walls = bh_map.get(prev_keys[-1]) if prev_keys else None
                fus_out = run_dominant_fusion(d_obj, rows, spot_bars_override=nse_bars, oi_walls=day_walls)
                sigs = fus_out.get("signals") or []
                tsum = fus_out.get("trade_summary") or {}
                v93_signals = len(sigs)
                v93_confirmed = sum(1 for s in sigs if s.get("grade") == "CONFIRMED")
                v93_trades = int(tsum.get("trades") or 0)
                v93_conf_wins = int(tsum.get("wins") or 0)
                v93_conf_pts = float(tsum.get("net_pts") or 0.0)
                v93_tp1_hits = int(tsum.get("tp1_hits") or 0)
                v93_traps_blocked = int(tsum.get("blocked_traps") or 0)
                v93_walls_blocked = int(tsum.get("blocked_walls") or 0)
                v93_total_trades += v93_trades
                v93_total_wins += v93_conf_wins
                v93_total_pts += v93_conf_pts
                v93_total_tp1 += v93_tp1_hits
                v93_total_blocked += (v93_traps_blocked + v93_walls_blocked)

        days_summary.append({
            "date": d_obj.strftime("%d-%b-%Y"),
            "date_iso": iso,
            "ticks": len(rows),
            "time_span": f"{rows[0]['time']} – {rows[-1]['time']}",
            "spot_open": spots[0],
            "spot_close": spots[-1],
            "spot_chg": round(spots[-1] - spots[0], 2),
            "oi_flips": oi_calls,
            "oi_wins": oi_wins,
            "oi_win_rate": round((oi_wins / oi_calls) * 100.0, 1) if oi_calls else 0.0,
            "oi_pts": round(oi_pts, 2),
            "v93_signals": v93_signals,
            "v93_confirmed": v93_confirmed,
            "v93_trades": v93_trades,
            "v93_conf_wins": v93_conf_wins,
            "v93_conf_pts": round(v93_conf_pts, 2),
            "v93_tp1_hits": v93_tp1_hits,
            "v93_traps_blocked": v93_traps_blocked,
            "v93_walls_blocked": v93_walls_blocked,
        })

    return {
        "recorded_days": len(days_summary),
        "full_session_days": full_days,
        "total_calls": total_oi_calls,
        "total_wins": total_oi_wins,
        "win_rate": round((total_oi_wins / total_oi_calls) * 100.0, 1) if total_oi_calls else 0.0,
        "net_pts": round(total_oi_pts, 2),
        "v93_trades": v93_total_trades,
        "v93_wins": v93_total_wins,
        "v93_win_rate": round((v93_total_wins / v93_total_trades) * 100.0, 1) if v93_total_trades else 0.0,
        "v93_net_pts": round(v93_total_pts, 2),
        "v93_tp1_hits": v93_total_tp1,
        "v93_total_blocked": v93_total_blocked,
        "collector": _get_scheduler_health(),
        "days": list(reversed(days_summary)),
    }


def _compute_metrics(trades: list[dict]) -> dict:
    n = len(trades)
    if n == 0:
        return {
            "trades": 0, "wins": 0, "losses": 0, "win_rate": 0.0,
            "net_pts": 0.0, "avg_pts": 0.0, "profit_factor": 0.0,
            "max_dd_pts": 0.0, "best_pts": 0.0, "worst_pts": 0.0,
            "equity_curve": [],
        }
    wins = sum(1 for t in trades if t["pnl_pts"] > 0)
    losses = n - wins
    gross_win = sum(t["pnl_pts"] for t in trades if t["pnl_pts"] > 0)
    gross_loss = abs(sum(t["pnl_pts"] for t in trades if t["pnl_pts"] < 0))
    net = sum(t["pnl_pts"] for t in trades)
    pf = round(gross_win / gross_loss, 2) if gross_loss > 0 else (99.0 if gross_win > 0 else 0.0)

    eq = 0.0
    peak = 0.0
    max_dd = 0.0
    curve = []
    for t in trades:
        eq = round(eq + t["pnl_pts"], 2)
        if eq > peak:
            peak = eq
        dd = peak - eq
        if dd > max_dd:
            max_dd = dd
        curve.append({"date": t["eval_date"], "eq_pts": eq, "pnl_pts": t["pnl_pts"]})

    return {
        "trades": n,
        "wins": wins,
        "losses": losses,
        "win_rate": round((wins / n) * 100.0, 1),
        "net_pts": round(net, 2),
        "avg_pts": round(net / n, 2),
        "profit_factor": pf,
        "max_dd_pts": round(max_dd, 2),
        "best_pts": round(max(t["pnl_pts"] for t in trades), 2),
        "worst_pts": round(min(t["pnl_pts"] for t in trades), 2),
        "equity_curve": curve,
    }


def run_nse_1month_backtest(force_refresh: bool = False) -> dict:
    """Runs strictly 100% NSE-only 1-month backtest (IndicesHistory + BhavCopy F&O + Live Archives)."""
    now_ts = time.time()
    with _BT_LOCK:
        cached_payload = _BT_CACHE.get("payload")
        if not force_refresh and isinstance(cached_payload, dict) and (now_ts - float(_BT_CACHE.get("ts", 0.0))) < RESULT_CACHE_TTL_SEC:
            return cached_payload

    today_dt = datetime.datetime.now(IST).date()
    win_start = today_dt - datetime.timedelta(days=30)
    warmup_start = today_dt - datetime.timedelta(days=55)

    sess = _get_nse_session()
    daily_idx = _fetch_nse_index_history(sess, warmup_start, today_dt)
    if not daily_idx:
        return {"ok": False, "error": "Unable to fetch NSE NIFTY 50 indicesHistory"}

    bhav_cache = _load_bhav_cache()
    cache_dirty = False
    target_rows = [d for d in daily_idx if d["date"] >= (win_start - datetime.timedelta(days=3))]

    for row in target_rows:
        iso = row["date_iso"]
        if iso in bhav_cache and isinstance(bhav_cache[iso], dict) and bhav_cache[iso].get("source") == "NSE_BHAVCOPY":
            continue
        url = f"https://nsearchives.nseindia.com/content/fo/BhavCopy_NSE_FO_0_0_0_{row['date']:%Y%m%d}_F_0000.csv.zip"
        parsed_bhav = None
        try:
            rr = sess.get(url, headers=NSE_HEADERS, timeout=(4, 8))
            if rr.status_code == 200:
                parsed_bhav = _parse_bhavcopy_zip(rr.content)
        except Exception:
            parsed_bhav = None
        if not parsed_bhav and row["date"] >= today_dt - datetime.timedelta(days=1):
            parsed_bhav = _archive_closing_fallback(row["date"])
        if parsed_bhav:
            bhav_cache[iso] = parsed_bhav
            cache_dirty = True

    if cache_dirty:
        _save_bhav_cache(bhav_cache)

    # Compute indicators strictly on NSE daily bars
    closes = [r["close"] for r in daily_idx]
    ema5 = _ema_list(closes, 5)
    ema9 = _ema_list(closes, 9)
    ema21 = _ema_list(closes, 21)
    rsi14 = _rsi_list(closes, 14)
    atr14 = _atr_list(daily_idx, 14)

    # Track Dominant daily leg over NSE OHLC
    dom_dir = 0
    cand_high = daily_idx[0]["high"]
    cand_low = daily_idx[0]["low"]
    day_records: list[dict] = []

    for i, bar in enumerate(daily_idx):
        if bar["high"] >= cand_high:
            cand_high = bar["high"]
        if bar["low"] <= cand_low:
            cand_low = bar["low"]
        pb = cand_high - bar["close"]
        bnc = bar["close"] - cand_low
        thr = max(60.0, atr14[i] * 0.75)

        if dom_dir == 0:
            if bnc >= thr and bar["close"] >= ema5[i]:
                dom_dir = 1
                cand_high = bar["high"]
            elif pb >= thr and bar["close"] <= ema5[i]:
                dom_dir = -1
                cand_low = bar["low"]
        elif dom_dir == 1:
            if pb >= thr and bar["close"] < ema5[i]:
                dom_dir = -1
                cand_low = bar["low"]
        elif dom_dir == -1:
            if bnc >= thr and bar["close"] > ema5[i]:
                dom_dir = 1
                cand_high = bar["high"]

        prev_close = daily_idx[i - 1]["close"] if i > 0 else bar["open"]
        day_chg = round(bar["close"] - prev_close, 2)
        bhav = bhav_cache.get(bar["date_iso"])

        # Institutional Futures OI Classification
        fut_regime = "NO_OI"
        if bhav and bhav.get("fut_doi", 0) != 0:
            fd = bhav["fut_doi"]
            if day_chg >= 0 and fd > 0:
                fut_regime = "LONG BUILDUP"
            elif day_chg >= 0 and fd < 0:
                fut_regime = "SHORT COVERING"
            elif day_chg < 0 and fd > 0:
                fut_regime = "SHORT BUILDUP"
            else:
                fut_regime = "LONG UNWINDING"

        day_records.append({
            "idx": i,
            **bar,
            "prev_close": prev_close,
            "chg_pts": day_chg,
            "ema5": round(ema5[i], 2),
            "ema9": round(ema9[i], 2),
            "ema21": round(ema21[i], 2),
            "rsi14": round(rsi14[i], 1),
            "atr14": round(atr14[i], 2),
            "dom_dir": dom_dir,
            "bhav": bhav,
            "fut_regime": fut_regime,
        })

    # Filter strictly to 1-month window [win_start .. today_dt]
    month_recs = [d for d in day_records if d["date"] >= win_start]
    base_trades: list[dict] = []
    fusion_trades: list[dict] = []
    traps_skipped = 0
    traps_saved_pts = 0.0
    ce_wall_holds = 0
    ce_wall_tests = 0
    pe_wall_holds = 0
    pe_wall_tests = 0
    eval_rows: list[dict] = []

    for m_idx in range(len(month_recs) - 1):
        cur = month_recs[m_idx]
        nxt = month_recs[m_idx + 1]
        bh = cur["bhav"]

        # Next-session realized move (Zero lookahead: Signal on Day t Close -> Measured on Day t+1 Close - Day t Close)
        next_c2c = round(nxt["close"] - cur["close"], 2)
        next_o2c = round(nxt["close"] - nxt["open"], 2)

        # Max-OI Wall Hold check on Day t+1
        if bh and bh.get("max_ce_strike", 0) > 0:
            ce_wall_tests += 1
            if nxt["close"] <= bh["max_ce_strike"] + 25.0:
                ce_wall_holds += 1
        if bh and bh.get("max_pe_strike", 0) > 0:
            pe_wall_tests += 1
            if nxt["close"] >= bh["max_pe_strike"] - 25.0:
                pe_wall_holds += 1

        # 1) BASE SIGNAL (Dominant Swing + Fast EMA Momentum without NSE OI check)
        base_sig_dir = 1 if (cur["dom_dir"] == 1 or (cur["close"] > cur["ema9"] and cur["ema5"] >= cur["ema9"])) else -1
        base_pnl = round(next_c2c * base_sig_dir, 2)
        base_trades.append({
            "sig_date": cur["date_str"],
            "eval_date": nxt["date_str"],
            "dir": "LONG" if base_sig_dir == 1 else "SHORT",
            "entry": cur["close"],
            "exit": nxt["close"],
            "pnl_pts": base_pnl,
        })

        # 2) NSE OI FUSION SIGNAL (Wall Clearance Guard + PCR Extremes + ΔDiff(K) & Futures OI Confluence)
        fusion_action = "TAKE"
        fusion_dir = base_sig_dir
        verdict = "NO BHAVCOPY"
        if bh:
            pcr = bh.get("pcr", 1.0)
            fut_reg = cur["fut_regime"]
            ddk = bh.get("d_diff_k", 0.0)
            max_ce = float(bh.get("max_ce_strike") or 0.0)
            max_pe = float(bh.get("max_pe_strike") or 0.0)
            ce_room = (max_ce - cur["close"]) if max_ce > 0 else 9999.0
            pe_room = (cur["close"] - max_pe) if max_pe > 0 else 9999.0

            # Rules (Zero future peek):
            # 1) Wall Clearance Shield: block BUY with <= 120 pts room under Max CE Resistance Strike; block SELL with <= 120 pts above Max PE Support
            # 2) Extreme Put Overcrowding (PCR >= 1.25) -> euphoric ceiling risk, skip new BUY
            # 3) Extreme Call Overcrowding (PCR <= 0.72) -> oversold short-squeeze risk, skip new SELL
            # 4) Distribution conflict (BUY while Futures OI shows LONG UNWINDING & PCR < 0.86) -> skip weak BUY
            if base_sig_dir == 1 and max_ce > 0 and ce_room <= 120.0:
                fusion_action = "SKIP_WALL"
                verdict = f"CE WALL SKIPPED ({max_ce:.0f}, +{ce_room:.0f}p room)"
            elif base_sig_dir == -1 and max_pe > 0 and pe_room <= 120.0:
                fusion_action = "SKIP_WALL"
                verdict = f"PE WALL SKIPPED ({max_pe:.0f}, +{pe_room:.0f}p room)"
            elif base_sig_dir == 1 and pcr >= 1.25:
                fusion_action = "SKIP_TRAP"
                verdict = f"OB EXTREME SKIPPED (PCR {pcr:.2f} >= 1.25)"
            elif base_sig_dir == -1 and pcr <= 0.72:
                fusion_action = "SKIP_TRAP"
                verdict = f"OS SQUEEZE SKIPPED (PCR {pcr:.2f} <= 0.72)"
            elif base_sig_dir == 1 and fut_reg == "LONG UNWINDING" and 0.72 < pcr < 0.86:
                fusion_action = "SKIP_TRAP"
                verdict = f"UNWINDING SKIPPED (PCR {pcr:.2f} · {fut_reg})"
            else:
                if (base_sig_dir == 1 and (fut_reg in ("LONG BUILDUP", "SHORT COVERING") or ddk >= 200.0)) or (
                    base_sig_dir == -1 and (fut_reg in ("SHORT BUILDUP", "LONG UNWINDING") or ddk <= -200.0)
                ):
                    verdict = f"OI CONFIRMED ({fut_reg} · Δ{ddk:+.0f}K · PCR {pcr:.2f})"
                else:
                    verdict = f"BALANCED OI (Δ{ddk:+.0f}K · PCR {pcr:.2f})"

            if fusion_action in ("SKIP_TRAP", "SKIP_WALL"):
                traps_skipped += 1
                if base_pnl < 0:
                    traps_saved_pts += abs(base_pnl)
                else:
                    traps_saved_pts -= base_pnl

        fus_pnl = round(next_c2c * fusion_dir, 2) if fusion_action == "TAKE" else 0.0
        if fusion_action == "TAKE":
            fusion_trades.append({
                "sig_date": cur["date_str"],
                "eval_date": nxt["date_str"],
                "dir": "LONG" if fusion_dir == 1 else "SHORT",
                "entry": cur["close"],
                "exit": nxt["close"],
                "pnl_pts": fus_pnl,
                "verdict": verdict,
            })

        eval_rows.append({
            "sig_date": cur["date_str"],
            "eval_date": nxt["date_str"],
            "spot_close": cur["close"],
            "next_close": nxt["close"],
            "next_move_pts": next_c2c,
            "next_o2c_pts": next_o2c,
            "base_dir": "BUY" if base_sig_dir == 1 else "SELL",
            "base_pnl": base_pnl,
            "fusion_action": fusion_action,
            "fusion_pnl": fus_pnl,
            "diff_k": bh["diff_k"] if bh else None,
            "d_diff_k": bh["d_diff_k"] if bh else None,
            "pcr": bh["pcr"] if bh else None,
            "max_ce": bh["max_ce_strike"] if bh else None,
            "max_pe": bh["max_pe_strike"] if bh else None,
            "fut_regime": cur["fut_regime"],
            "verdict": verdict,
        })

    base_metrics = _compute_metrics(base_trades)
    fusion_metrics = _compute_metrics(fusion_trades)
    intraday_archive_bt = _run_intraday_nse_archive_backtest(bhav_cache)
    walls_skipped = sum(1 for r in eval_rows if r["fusion_action"] == "SKIP_WALL")

    payload = {
        "ok": True,
        "data_source": "100% NSE Official (indicesHistory + BhavCopy_NSE_FO + Live Recorded NSE Archives)",
        "window": {
            "from": month_recs[0]["date_str"] if month_recs else "",
            "to": month_recs[-1]["date_str"] if month_recs else "",
            "trading_days": len(month_recs),
            "evaluated_sessions": len(eval_rows),
            "bhavcopy_days_loaded": sum(1 for r in month_recs if r["bhav"] and r["bhav"].get("source") == "NSE_BHAVCOPY"),
        },
        "base_strategy": base_metrics,
        "oi_fusion_strategy": fusion_metrics,
        "oi_edge_summary": {
            "traps_skipped": traps_skipped,
            "walls_skipped": walls_skipped,
            "trap_net_pts_saved": round(traps_saved_pts, 2),
            "win_rate_lift_pct": round(fusion_metrics["win_rate"] - base_metrics["win_rate"], 1),
            "ce_wall_hold_rate": round((ce_wall_holds / ce_wall_tests) * 100.0, 1) if ce_wall_tests else 0.0,
            "ce_wall_counts": f"{ce_wall_holds}/{ce_wall_tests}",
            "pe_wall_hold_rate": round((pe_wall_holds / pe_wall_tests) * 100.0, 1) if pe_wall_tests else 0.0,
            "pe_wall_counts": f"{pe_wall_holds}/{pe_wall_tests}",
        },
        "intraday_archive_backtest": intraday_archive_bt,
        "daily_ledger": list(reversed(eval_rows)),
        "generated_at_ist": datetime.datetime.now(IST).strftime("%d-%b-%Y %H:%M:%S IST"),
    }

    with _BT_LOCK:
        _BT_CACHE["ts"] = time.time()
        _BT_CACHE["payload"] = payload
    return payload


if __name__ == "__main__":
    t0 = time.time()
    out = run_nse_1month_backtest(force_refresh=True)
    print(f"Elapsed: {time.time() - t0:.2f}s | OK: {out.get('ok')}")
    print("WINDOW:", out.get("window"))
    print("BASE:", {k: v for k, v in (out.get("base_strategy") or {}).items() if k != "equity_curve"})
    print("FUSION:", {k: v for k, v in (out.get("oi_fusion_strategy") or {}).items() if k != "equity_curve"})
    print("EDGE:", out.get("oi_edge_summary"))
    print("INTRADAY ARCHIVE:", {k: v for k, v in (out.get("intraday_archive_backtest") or {}).items() if k != "days"})
    for row in out.get("daily_ledger", [])[:6]:
        print(" ", row["sig_date"], "->", row["eval_date"], row["base_dir"], f"base={row['base_pnl']:+.1f}", f"fus={row['fusion_pnl']:+.1f}", row["fut_regime"], "|", row["verdict"])
