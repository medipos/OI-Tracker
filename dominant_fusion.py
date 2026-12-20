"""Dominant High/Low + Institutional CE/PE Blast [v9.3] fused with live NSE Option Chain Diff (K)."""
from __future__ import annotations

import datetime
import math
import threading
import time

import requests
import truststore

truststore.inject_into_ssl()

IST = datetime.timezone(datetime.timedelta(hours=5, minutes=30))
YAHOO_HEADERS = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/131.0.0.0 Safari/537.36"}

_CACHE_LOCK = threading.Lock()
_SPOT_CACHE: dict[str, object] = {"ts": 0.0, "date_iso": "", "bars": []}


def _fetch_yahoo_chart_5m(symbol: str, range_str: str = "5d") -> list[dict]:
    url = f"https://query1.finance.yahoo.com/v8/finance/chart/{symbol}?range={range_str}&interval=5m"
    r = requests.get(url, headers=YAHOO_HEADERS, timeout=10)
    r.raise_for_status()
    res = r.json()["chart"]["result"][0]
    ts_list = res.get("timestamp") or []
    quote = (res.get("indicators") or {}).get("quote", [{}])[0]
    opens = quote.get("open") or []
    highs = quote.get("high") or []
    lows = quote.get("low") or []
    closes = quote.get("close") or []
    vols = quote.get("volume") or []

    bars = []
    for i, ts in enumerate(ts_list):
        o = opens[i] if i < len(opens) else None
        h = highs[i] if i < len(highs) else None
        l = lows[i] if i < len(lows) else None
        c = closes[i] if i < len(closes) else None
        v = vols[i] if i < len(vols) else 0
        if o is None or h is None or l is None or c is None:
            continue
        dt = datetime.datetime.fromtimestamp(ts, IST).replace(second=0, microsecond=0)
        bars.append({
            "dt": dt,
            "date_iso": dt.strftime("%Y-%m-%d"),
            "time": dt.strftime("%H:%M"),
            "open": round(float(o), 2),
            "high": round(float(h), 2),
            "low": round(float(l), 2),
            "close": round(float(c), 2),
            "volume": float(v or 0.0),
        })
    return bars


def fetch_nifty_5m_spot_with_volume(force: bool = False) -> list[dict]:
    """Fetches 5 trading days of NIFTY 5m candles (^NSEI) enriched with aligned NIFTYBEES.NS volume."""
    now_ts = time.time()
    today_iso = datetime.datetime.now(IST).strftime("%Y-%m-%d")
    with _CACHE_LOCK:
        cached = _SPOT_CACHE.get("bars") or []
        if not force and cached and _SPOT_CACHE.get("date_iso") == today_iso and (now_ts - float(_SPOT_CACHE.get("ts", 0.0))) < 60.0:
            return [dict(b) for b in cached]

    spot_bars = _fetch_yahoo_chart_5m("%5ENSEI", range_str="5d")
    vol_map: dict[str, float] = {}
    try:
        bee_bars = _fetch_yahoo_chart_5m("NIFTYBEES.NS", range_str="5d")
        for b in bee_bars:
            if b["volume"] > 0:
                vol_map[f"{b['date_iso']} {b['time']}"] = b["volume"]
    except Exception:
        pass

    merged = []
    for b in spot_bars:
        key = f"{b['date_iso']} {b['time']}"
        v = vol_map.get(key, 0.0)
        if v <= 0.0:
            # Clean tick-range fallback if ETF volume bar is 0 (e.g. closing print)
            v = max(1.0, abs(b["high"] - b["low"]) * 100.0)
        nb = dict(b)
        nb["volume"] = v
        merged.append(nb)

    with _CACHE_LOCK:
        _SPOT_CACHE["ts"] = now_ts
        _SPOT_CACHE["date_iso"] = today_iso
        _SPOT_CACHE["bars"] = merged
    return [dict(b) for b in merged]


def _ema_series(vals: list[float], period: int) -> list[float]:
    if not vals:
        return []
    k = 2.0 / (period + 1.0)
    out = [vals[0]]
    for i in range(1, len(vals)):
        out.append(vals[i] * k + out[-1] * (1.0 - k))
    return out


def _sma_series(vals: list[float], period: int) -> list[float | None]:
    out: list[float | None] = []
    acc = 0.0
    for i, v in enumerate(vals):
        acc += v
        if i >= period:
            acc -= vals[i - period]
        out.append((acc / period) if i >= period - 1 else (acc / (i + 1)))
    return out


def _atr_series(bars: list[dict], period: int = 14) -> list[float]:
    trs: list[float] = []
    for i, b in enumerate(bars):
        hl = b["high"] - b["low"]
        if i == 0:
            trs.append(hl)
        else:
            pc = bars[i - 1]["close"]
            trs.append(max(hl, abs(b["high"] - pc), abs(b["low"] - pc)))
    # Wilder RMA matching ta.atr
    out: list[float] = []
    alpha = 1.0 / period
    rma = trs[0] if trs else 1.0
    for tr in trs:
        rma = alpha * tr + (1.0 - alpha) * rma
        out.append(max(rma, 0.25))
    return out


def _rsi_series(closes: list[float], period: int = 14) -> list[float]:
    n = len(closes)
    if n == 0:
        return []
    out = [50.0] * n
    avg_gain = 0.0
    avg_loss = 0.0
    alpha = 1.0 / period
    for i in range(1, n):
        chg = closes[i] - closes[i - 1]
        gain = max(chg, 0.0)
        loss = max(-chg, 0.0)
        avg_gain = alpha * gain + (1.0 - alpha) * avg_gain
        avg_loss = alpha * loss + (1.0 - alpha) * avg_loss
        if i < period:
            out[i] = 50.0
        elif avg_loss == 0.0:
            out[i] = 100.0
        else:
            rs = avg_gain / avg_loss
            out[i] = 100.0 - (100.0 / (1.0 + rs))
    return out


def _nearest_oi_for_time(t_str: str, oi_rows: list[dict]) -> dict | None:
    if not oi_rows:
        return None
    hh, mm = map(int, t_str.split(":"))
    target_m = hh * 60 + mm
    best = None
    best_dist = 999
    best_idx = 0
    for idx, r in enumerate(oi_rows):
        rt = str(r.get("time", ""))
        if ":" not in rt:
            continue
        rh, rm = map(int, rt.split(":")[:2])
        m = rh * 60 + rm
        dist = abs(m - target_m)
        if dist <= 6 and dist < best_dist:
            best_dist = dist
            best = r
            best_idx = idx
    if best is None:
        return None

    # Find ~15-minute baseline prior OI point by timestamp (independent of 3m vs 5m density)
    prev_15_idx = 0
    for j in range(best_idx, -1, -1):
        rtj = str(oi_rows[j].get("time", ""))
        if ":" not in rtj:
            continue
        jh, jm = map(int, rtj.split(":")[:2])
        if (target_m - (jh * 60 + jm)) >= 12:
            prev_15_idx = j
            break

    prev_dk = float(oi_rows[prev_15_idx]["diff_k"])
    prev_dk5 = float(oi_rows[max(0, best_idx - 1)]["diff_k"])
    prev_ce = int(oi_rows[max(0, best_idx - 1)]["ce_oi"])
    prev_pe = int(oi_rows[max(0, best_idx - 1)]["pe_oi"])
    return {
        "diff_k": float(best["diff_k"]),
        "delta_k_15m": round(float(best["diff_k"]) - prev_dk, 2),
        "delta_k_5m": round(float(best["diff_k"]) - prev_dk5, 2),
        "ce_oi": int(best["ce_oi"]),
        "pe_oi": int(best["pe_oi"]),
        "ce_chg_step": int(best["ce_oi"]) - prev_ce,
        "pe_chg_step": int(best["pe_oi"]) - prev_pe,
        "trend": str(best.get("trend", "CHOPPY / CONSOLIDATION")),
        "pcr": float(best.get("pcr", 0.0)),
    }


def _grade_signal_with_oi(
    sig_kind: str,
    sig_price: float,
    oi_ctx: dict | None,
    oi_walls: dict | None = None,
    wall_clearance: float = 120.0,
) -> tuple[str, str, int]:
    """Cross-checks v9.3 signal against Option-Wall clearance + ΔDiff(K) 15m/5m slope & trend."""
    is_bull_sig = sig_kind in ("BUY", "CE_BLAST")
    if oi_walls:
        max_ce = float(oi_walls.get("max_ce_strike") or 0.0)
        max_pe = float(oi_walls.get("max_pe_strike") or 0.0)
        if is_bull_sig and max_ce > 0.0 and 0.0 <= (max_ce - sig_price) <= wall_clearance:
            return "WALL_BLOCK", f"CE WALL {max_ce:.0f} (+{max_ce - sig_price:.0f}p room)", 22
        if not is_bull_sig and max_pe > 0.0 and 0.0 <= (sig_price - max_pe) <= wall_clearance:
            return "WALL_BLOCK", f"PE WALL {max_pe:.0f} (+{sig_price - max_pe:.0f}p room)", 22

    if oi_ctx is None:
        return "NO_OI", "Spot Only (No OI Tick)", 55

    tr = oi_ctx["trend"].upper()
    dk = oi_ctx["delta_k_15m"]
    dk5 = float(oi_ctx.get("delta_k_5m") or 0.0)
    if is_bull_sig:
        if ("BULL" in tr and dk >= -5.0) or dk >= 18.0 or (dk5 >= 10.0 and dk >= -15.0) or (sig_kind == "CE_BLAST" and oi_ctx["ce_chg_step"] < 0 and dk >= 0.0):
            return "CONFIRMED", f"OI CONFIRMED ({tr[:4]}, Δ{dk:+.1f}K)", 92
        if "BEAR" in tr and dk <= -12.0:
            return "CONFLICT", f"OI TRAP RISK ({tr[:4]}, Δ{dk:+.1f}K)", 28
        return "CHOP_CAUTION", f"OI CAUTION ({'CHOP' if 'CHOP' in tr else tr[:4]}, Δ{dk:+.1f}K)", 62
    else:
        if ("BEAR" in tr and dk <= 5.0) or dk <= -18.0 or (dk5 <= -10.0 and dk <= 15.0) or (sig_kind == "PE_BLAST" and oi_ctx["pe_chg_step"] < 0 and dk <= 0.0):
            return "CONFIRMED", f"OI CONFIRMED ({tr[:4]}, Δ{dk:+.1f}K)", 92
        if "BULL" in tr and dk >= 12.0:
            return "CONFLICT", f"OI TRAP RISK ({tr[:4]}, Δ{dk:+.1f}K)", 28
        return "CHOP_CAUTION", f"OI CAUTION ({'CHOP' if 'CHOP' in tr else tr[:4]}, Δ{dk:+.1f}K)", 62


def _simulate_intraday_trades(out_bars: list[dict], signals: list[dict]) -> dict:
    """Simulates non-repainting forward entries from confirm_idx using TP1 partial + BE ratchet + opposite-signal exit."""
    if not out_bars or not signals:
        return {
            "trades": 0, "wins": 0, "win_rate": 0.0, "net_pts": 0.0,
            "tp1_hits": 0, "blocked_traps": 0, "blocked_walls": 0,
        }

    blocked_traps = sum(1 for s in signals if s["grade"] == "CONFLICT")
    blocked_walls = sum(1 for s in signals if s["grade"] == "WALL_BLOCK")

    # Map opposite-direction confirmation indices for clean reversal exits
    ordered = sorted(signals, key=lambda s: int(s.get("confirm_idx", s["bar_idx"])))
    taken = [s for s in ordered if s["grade"] not in ("CONFLICT", "WALL_BLOCK")]

    wins = 0
    tp1_hits = 0
    net_pts = 0.0

    for s in ordered:
        c_idx = int(s.get("confirm_idx", s["bar_idx"]))
        c_idx = max(0, min(len(out_bars) - 1, c_idx))
        entry_px = out_bars[c_idx]["close"]
        atr_pt = max(12.0, float(out_bars[c_idx].get("atr14") or 20.0))
        tp1_pts = max(35.0, round(atr_pt * 1.40, 1))
        sl_pts = max(35.0, round(atr_pt * 1.80, 1))
        be_pts = 5.0
        sig_dir = 1 if s["type"] in ("BUY", "CE_BLAST") else -1

        s["entry_price"] = entry_px
        s["tp1_price"] = round(entry_px + tp1_pts * sig_dir, 2)
        s["sl_price"] = round(entry_px - sl_pts * sig_dir, 2)
        s["be_price"] = round(entry_px + be_pts * sig_dir, 2)

        if s["grade"] in ("CONFLICT", "WALL_BLOCK"):
            s["trade_status"] = "BLOCKED"
            s["realized_pts"] = 0.0
            s["exit_time"] = None
            s["exit_price"] = None
            continue

        # Find earliest subsequent actionable opposite signal
        opp_exit_idx = len(out_bars) - 1
        opp_found = False
        for nxt in taken:
            nx_idx = int(nxt.get("confirm_idx", nxt["bar_idx"]))
            nx_dir = 1 if nxt["type"] in ("BUY", "CE_BLAST") else -1
            if nx_idx > c_idx and nx_dir != sig_dir:
                opp_exit_idx = nx_idx
                opp_found = True
                break

        tp1_hit = False
        realized = 0.0
        exit_px = entry_px
        exit_time = out_bars[-1]["time"]
        status = "OPEN"

        for k in range(c_idx + 1, min(len(out_bars), opp_exit_idx + 1)):
            bk = out_bars[k]
            lo, hi = bk["low"], bk["high"]
            if not tp1_hit:
                sl_hit = (sig_dir == 1 and lo <= s["sl_price"]) or (sig_dir == -1 and hi >= s["sl_price"])
                tp_hit = (sig_dir == 1 and hi >= s["tp1_price"]) or (sig_dir == -1 and lo <= s["tp1_price"])
                if sl_hit:
                    realized = -sl_pts
                    exit_px = s["sl_price"]
                    exit_time = bk["time"]
                    status = "LOSS_SL"
                    break
                if tp_hit:
                    tp1_hit = True
                    tp1_hits += 1
                    status = "TP1_BE_OPEN"
            else:
                be_hit = (sig_dir == 1 and lo <= s["be_price"]) or (sig_dir == -1 and hi >= s["be_price"])
                if be_hit:
                    realized = 0.5 * tp1_pts + 0.5 * be_pts
                    exit_px = s["be_price"]
                    exit_time = bk["time"]
                    status = "WIN_TP1_BE"
                    break

            if k == opp_exit_idx:
                exit_px = bk["close"]
                exit_time = bk["time"]
                rem_pts = (exit_px - entry_px) * sig_dir
                if tp1_hit:
                    realized = 0.5 * tp1_pts + 0.5 * rem_pts
                    status = "WIN_TP1_TRAIL" if realized > 0 else "LOSS_TRAIL"
                else:
                    realized = rem_pts
                    if opp_found:
                        status = "WIN_FLIP" if realized > 0 else "LOSS_FLIP"
                    else:
                        status = "WIN_EOD" if realized > 0 else "LOSS_EOD"
                break

        if c_idx >= len(out_bars) - 1:
            status = "ACTIVE_ENTRY"
            realized = 0.0
            exit_px = entry_px
            exit_time = out_bars[-1]["time"]

        realized = round(realized, 2)
        s["trade_status"] = status
        s["realized_pts"] = realized
        s["exit_price"] = round(exit_px, 2)
        s["exit_time"] = exit_time

        if status != "ACTIVE_ENTRY":
            net_pts += realized
            if realized > 0:
                wins += 1

    closed_cnt = sum(1 for s in taken if s.get("trade_status") != "ACTIVE_ENTRY")
    return {
        "trades": closed_cnt,
        "wins": wins,
        "win_rate": round((wins / closed_cnt) * 100.0, 1) if closed_cnt else 0.0,
        "net_pts": round(net_pts, 2),
        "tp1_hits": tp1_hits,
        "blocked_traps": blocked_traps,
        "blocked_walls": blocked_walls,
    }


def run_dominant_fusion(
    today_date: datetime.date,
    oi_rows: list[dict],
    base_swing_atr: float = 2.10,
    open_swing_atr: float = 0.95,
    min_leg_atr: float = 1.80,
    confirm_bars: int = 2,
    min_spacing_bars: int = 6,
    blast_body_atr: float = 1.25,
    vol_spike_mult: float = 1.35,
    blast_cooldown: int = 4,
    force_spot_refresh: bool = False,
    spot_bars_override: list[dict] | None = None,
    oi_walls: dict | None = None,
) -> dict:
    """Computes Dominant High/Low + CE/PE Blast [v9.3] over live or NSE-archived 5m Spot bars fused with Option Chain OI."""
    today_iso = today_date.strftime("%Y-%m-%d")
    try:
        all_bars = list(spot_bars_override) if spot_bars_override is not None else fetch_nifty_5m_spot_with_volume(force=force_spot_refresh)
    except Exception as exc:
        return {"ok": False, "error": str(exc), "bars": [], "signals": [], "zigzag": [], "summary": {}}

    if not all_bars:
        return {"ok": True, "bars": [], "signals": [], "zigzag": [], "summary": {"status": "NO_SPOT_DATA"}}

    closes = [b["close"] for b in all_bars]
    vols = [b["volume"] for b in all_bars]
    ema9 = _ema_series(closes, 9)
    ema21 = _ema_series(closes, 21)
    ema50 = _ema_series(closes, 50)
    rsi14 = _rsi_series(closes, 14)
    raw_atr = _atr_series(all_bars, 14)
    smooth_atr_list = _sma_series(raw_atr, 14)
    avg_vol_list = _sma_series(vols, 20)

    # Session VWAP (resets on new day)
    vwap_list: list[float] = []
    cum_pv = 0.0
    cum_v = 0.0
    for i, b in enumerate(all_bars):
        if i == 0 or b["date_iso"] != all_bars[i - 1]["date_iso"]:
            cum_pv = 0.0
            cum_v = 0.0
        hlc3 = (b["high"] + b["low"] + b["close"]) / 3.0
        v = max(b["volume"], 1.0)
        cum_pv += hlc3 * v
        cum_v += v
        vwap_list.append(cum_pv / cum_v)

    # Restrict signal output to target date, while keeping full multi-day indicator warmup
    today_indices = [i for i, b in enumerate(all_bars) if b["date_iso"] == today_iso]
    if not today_indices:
        return {
            "ok": True,
            "today_iso": today_iso,
            "bars": [],
            "signals": [],
            "zigzag": [],
            "summary": {
                "status": "WAITING_TODAY_CANDLES",
                "regime": "WAITING",
                "total_signals": 0,
                "confirmed_signals": 0,
            },
        }

    # State machine (matching v9.3 exact logic)
    dir_state = 0
    cand_high = None
    cand_high_bar = None
    cand_high_low = None
    cand_low = None
    cand_low_bar = None
    cand_low_high = None
    last_piv_val = None
    last_piv_bar = None
    last_blast_bar = None
    day_open_low = None

    day_bar_map: dict[int, int] = {}
    out_bars: list[dict] = []
    signals: list[dict] = []
    zigzag_pts: list[dict] = []

    tf_mult = 1.0  # 5-minute timeframe
    start_bar = today_indices[0]

    for i in today_indices:
        b = all_bars[i]
        t_str = b["time"]
        hh, mm = map(int, t_str.split(":"))
        mins_day = hh * 60 + mm
        in_active_sess = (9 * 60 + 15) <= mins_day <= (15 * 60 + 5)
        in_open_win = (9 * 60 + 15) <= mins_day <= (10 * 60 + 5)

        if i == start_bar:
            dir_state = 0
            cand_high = b["high"]
            cand_high_bar = i
            cand_high_low = b["low"]
            cand_low = b["low"]
            cand_low_bar = i
            cand_low_high = b["high"]
            last_piv_val = None
            last_piv_bar = None
            last_blast_bar = None
            day_open_low = b["low"]

        if in_open_win:
            day_open_low = b["low"] if day_open_low is None else min(day_open_low, b["low"])

        r_atr = raw_atr[i]
        s_atr = float(smooth_atr_list[i] or r_atr)
        atr_unit = s_atr * tf_mult
        active_mult = open_swing_atr if in_open_win else base_swing_atr
        min_rev_pts = atr_unit * active_mult
        min_leg_pts = (atr_unit * 1.10) if in_open_win else (atr_unit * min_leg_atr)
        req_conf = 1 if in_open_win else confirm_bars
        req_space = 2 if in_open_win else min_spacing_bars

        e9 = ema9[i]
        e21 = ema21[i]
        e50 = ema50[i]
        e50_lag = ema50[max(0, i - 4)]
        vwap_v = vwap_list[i]
        rsi_v = rsi14[i]
        rsi_prev = rsi14[i - 1] if i > 0 else rsi_v
        rsi_falling = rsi_v < rsi_prev
        rsi_rising = rsi_v > rsi_prev

        strong_bull_trend = (not in_open_win) and (b["close"] > e21) and (e9 > e21) and (b["close"] > vwap_v)
        bearish_trend = (i >= 4) and (b["close"] < e21) and (e21 < e50) and (e50 < e50_lag)

        buy_sig = False
        sell_sig = False
        local_idx = len(out_bars)
        day_bar_map[i] = local_idx

        if in_active_sess:
            if cand_high is None or b["high"] >= cand_high:
                cand_high = b["high"]
                cand_high_bar = i
                cand_high_low = b["low"]
            if cand_low is None or b["low"] <= cand_low:
                cand_low = b["low"]
                cand_low_bar = i
                cand_low_high = b["high"]

            high_bars = i - cand_high_bar
            low_bars = i - cand_low_bar
            pb = cand_high - b["close"]
            bnc = b["close"] - cand_low
            sell_leg = pb if last_piv_val is None else (cand_high - last_piv_val)
            buy_leg = bnc if last_piv_val is None else (last_piv_val - cand_low)

            open_spike_sz = (cand_high - day_open_low) if (cand_high is not None and day_open_low is not None) else 0.0
            open_peak_reject = in_open_win and (open_spike_sz >= s_atr * 1.35) and (b["close"] < b["open"]) and (pb >= min_rev_pts)
            big_sell_leg = sell_leg >= min_leg_pts * 1.80
            huge_sell_leg = sell_leg >= min_leg_pts * 1.90
            big_buy_leg = buy_leg >= min_leg_pts * 1.40

            open_buy_fast = in_open_win and (bnc >= atr_unit * 1.85) and (b["close"] > cand_low_high) and (b["close"] > b["open"])
            eff_strong_bull = strong_bull_trend and not (big_sell_leg and pb >= atr_unit * 1.72 and b["close"] < e9 and b["close"] < cand_high_low and b["close"] < b["open"])
            bear_break_ok = open_peak_reject or ((b["close"] < e9) and (b["close"] < e21 or pb >= min_rev_pts or (big_sell_leg and pb >= atr_unit * 1.72 and b["close"] < cand_high_low)))
            ct_buy_fast = big_buy_leg and (bnc >= atr_unit * 2.15) and (b["close"] > e9) and (b["close"] > cand_low_high) and (b["close"] > b["open"])
            bull_break_ok = open_buy_fast or ct_buy_fast or ((b["close"] > e9) and (b["close"] > e21) and not bearish_trend)

            rsi_sell_ok = open_peak_reject or (rsi_falling and rsi_v < 64.0)
            rsi_buy_ok = open_buy_fast or (rsi_rising and rsi_v > 34.0)

            is_fast_bear = (not in_open_win) and (b["close"] < e9) and (b["close"] < cand_high_low) and (b["close"] < b["open"])
            eff_rev_sell = (atr_unit * 1.45) if (is_fast_bear and bearish_trend and b["close"] < e21 and huge_sell_leg) else ((atr_unit * 1.72) if (is_fast_bear and big_sell_leg) else min_rev_pts)
            eff_rev_buy = (atr_unit * 1.85) if open_buy_fast else min_rev_pts

            sell_conf = 1 if ((not in_open_win) and b["close"] < e9 and b["close"] < cand_high_low and b["close"] < b["open"] and pb >= atr_unit * 1.40) else req_conf
            buy_conf = 1 if ((not in_open_win) and b["close"] > e9 and b["close"] > cand_low_high and b["close"] > b["open"] and bnc >= atr_unit * 1.40) else req_conf

            if dir_state == 0:
                if pb >= min_rev_pts and high_bars >= req_conf and not eff_strong_bull and bear_break_ok and rsi_sell_ok:
                    piv_local_idx = day_bar_map.get(cand_high_bar, 0)
                    oi_ctx = _nearest_oi_for_time(all_bars[cand_high_bar]["time"], oi_rows)
                    grade, note, score = _grade_signal_with_oi("SELL", cand_high, oi_ctx, oi_walls)
                    signals.append({
                        "type": "SELL", "bar_idx": piv_local_idx, "confirm_idx": local_idx,
                        "time": all_bars[cand_high_bar]["time"],
                        "price": cand_high, "grade": grade, "note": note, "score": score,
                        "diff_k": oi_ctx["diff_k"] if oi_ctx else None,
                    })
                    zigzag_pts.append({"bar_idx": piv_local_idx, "time": all_bars[cand_high_bar]["time"], "price": cand_high, "kind": "HIGH"})
                    last_piv_val, last_piv_bar = cand_high, cand_high_bar
                    dir_state = -1
                    cand_low, cand_low_bar, cand_low_high = b["low"], i, b["high"]
                    sell_sig = True
                elif bnc >= min_rev_pts and low_bars >= req_conf and bull_break_ok and rsi_buy_ok:
                    piv_local_idx = day_bar_map.get(cand_low_bar, 0)
                    oi_ctx = _nearest_oi_for_time(all_bars[cand_low_bar]["time"], oi_rows)
                    grade, note, score = _grade_signal_with_oi("BUY", cand_low, oi_ctx, oi_walls)
                    signals.append({
                        "type": "BUY", "bar_idx": piv_local_idx, "confirm_idx": local_idx,
                        "time": all_bars[cand_low_bar]["time"],
                        "price": cand_low, "grade": grade, "note": note, "score": score,
                        "diff_k": oi_ctx["diff_k"] if oi_ctx else None,
                    })
                    zigzag_pts.append({"bar_idx": piv_local_idx, "time": all_bars[cand_low_bar]["time"], "price": cand_low, "kind": "LOW"})
                    last_piv_val, last_piv_bar = cand_low, cand_low_bar
                    dir_state = 1
                    cand_high, cand_high_bar, cand_high_low = b["high"], i, b["low"]
                    buy_sig = True
            elif dir_state == 1:
                spacing_ok = last_piv_bar is None or (cand_high_bar - last_piv_bar) >= req_space
                if pb >= eff_rev_sell and sell_leg >= min_leg_pts and high_bars >= sell_conf and spacing_ok and not eff_strong_bull and bear_break_ok and rsi_sell_ok:
                    piv_local_idx = day_bar_map.get(cand_high_bar, len(out_bars))
                    oi_ctx = _nearest_oi_for_time(all_bars[cand_high_bar]["time"], oi_rows)
                    grade, note, score = _grade_signal_with_oi("SELL", cand_high, oi_ctx, oi_walls)
                    signals.append({
                        "type": "SELL", "bar_idx": piv_local_idx, "confirm_idx": local_idx,
                        "time": all_bars[cand_high_bar]["time"],
                        "price": cand_high, "grade": grade, "note": note, "score": score,
                        "diff_k": oi_ctx["diff_k"] if oi_ctx else None,
                    })
                    zigzag_pts.append({"bar_idx": piv_local_idx, "time": all_bars[cand_high_bar]["time"], "price": cand_high, "kind": "HIGH"})
                    last_piv_val, last_piv_bar = cand_high, cand_high_bar
                    dir_state = -1
                    cand_low, cand_low_bar, cand_low_high = b["low"], i, b["high"]
                    sell_sig = True
            elif dir_state == -1:
                spacing_ok = last_piv_bar is None or (cand_low_bar - last_piv_bar) >= req_space
                if bnc >= eff_rev_buy and buy_leg >= min_leg_pts and low_bars >= buy_conf and spacing_ok and bull_break_ok and rsi_buy_ok:
                    piv_local_idx = day_bar_map.get(cand_low_bar, len(out_bars))
                    oi_ctx = _nearest_oi_for_time(all_bars[cand_low_bar]["time"], oi_rows)
                    grade, note, score = _grade_signal_with_oi("BUY", cand_low, oi_ctx, oi_walls)
                    signals.append({
                        "type": "BUY", "bar_idx": piv_local_idx, "confirm_idx": local_idx,
                        "time": all_bars[cand_low_bar]["time"],
                        "price": cand_low, "grade": grade, "note": note, "score": score,
                        "diff_k": oi_ctx["diff_k"] if oi_ctx else None,
                    })
                    zigzag_pts.append({"bar_idx": piv_local_idx, "time": all_bars[cand_low_bar]["time"], "price": cand_low, "kind": "LOW"})
                    last_piv_val, last_piv_bar = cand_low, cand_low_bar
                    dir_state = 1
                    cand_high, cand_high_bar, cand_high_low = b["high"], i, b["low"]
                    buy_sig = True

        # Institutional CE / PE Blast Signals (Price Spread + Real Volume Surge + Option Chain OI Unwinding Check)
        bar_spread = max(b["high"] - b["low"], 0.05)
        buy_press = (b["close"] - b["low"]) / bar_spread
        sell_press = (b["high"] - b["close"]) / bar_spread
        avg_v = float(avg_vol_list[i] or 0.0)
        vol_surge = True if avg_v <= 0 else (b["volume"] >= avg_v * vol_spike_mult)
        blast_range_ok = abs(b["close"] - b["open"]) >= (s_atr * blast_body_atr)
        blast_cd_ok = last_blast_bar is None or (i - last_blast_bar >= blast_cooldown)
        blast_ready = in_active_sess and blast_cd_ok and vol_surge and blast_range_ok

        oi_now = _nearest_oi_for_time(t_str, oi_rows)
        ce_unwinding = True if oi_now is None else (oi_now["ce_chg_step"] < 0 or oi_now["delta_k_15m"] > 0 or "BULL" in oi_now["trend"])
        pe_unwinding = True if oi_now is None else (oi_now["pe_chg_step"] < 0 or oi_now["delta_k_15m"] < 0 or "BEAR" in oi_now["trend"])

        ce_blast = blast_ready and (b["close"] > b["open"]) and buy_press >= 0.65 and b["close"] > e21 and ce_unwinding and not buy_sig
        pe_blast = blast_ready and (b["close"] < b["open"]) and sell_press >= 0.65 and b["close"] < e21 and pe_unwinding and not sell_sig

        if ce_blast:
            last_blast_bar = i
            grade, note, score = _grade_signal_with_oi("CE_BLAST", b["close"], oi_now, oi_walls)
            signals.append({
                "type": "CE_BLAST", "bar_idx": local_idx, "confirm_idx": local_idx, "time": t_str,
                "price": b["low"], "grade": grade, "note": note, "score": score,
                "diff_k": oi_now["diff_k"] if oi_now else None,
            })
        elif pe_blast:
            last_blast_bar = i
            grade, note, score = _grade_signal_with_oi("PE_BLAST", b["close"], oi_now, oi_walls)
            signals.append({
                "type": "PE_BLAST", "bar_idx": local_idx, "confirm_idx": local_idx, "time": t_str,
                "price": b["high"], "grade": grade, "note": note, "score": score,
                "diff_k": oi_now["diff_k"] if oi_now else None,
            })

        out_bars.append({
            "time": t_str,
            "open": b["open"],
            "high": b["high"],
            "low": b["low"],
            "close": b["close"],
            "volume": round(b["volume"]),
            "ema9": round(e9, 2),
            "ema21": round(e21, 2),
            "ema50": round(e50, 2),
            "vwap": round(vwap_v, 2),
            "rsi14": round(rsi_v, 1),
            "atr14": round(s_atr, 2),
            "regime": dir_state,
            "diff_k": oi_now["diff_k"] if oi_now else None,
            "oi_trend": oi_now["trend"] if oi_now else None,
        })

    # Overall fused confluence verdict on latest bar
    last_bar = out_bars[-1] if out_bars else None
    last_oi = _nearest_oi_for_time(last_bar["time"], oi_rows) if last_bar else None
    regime_lbl = "BULL LEG (BUY)" if dir_state == 1 else ("BEAR LEG (SELL)" if dir_state == -1 else "INITIALIZING")
    if last_oi:
        oi_t = last_oi["trend"].upper()
        if dir_state == 1 and "BULL" in oi_t:
            fusion_verdict = "STRONG BULL CONFLUENCE"
            fusion_tone = "bull"
        elif dir_state == -1 and "BEAR" in oi_t:
            fusion_verdict = "STRONG BEAR CONFLUENCE"
            fusion_tone = "bear"
        elif "CHOP" in oi_t:
            fusion_verdict = f"{regime_lbl} · OI CHOPPY"
            fusion_tone = "chop"
        elif dir_state != 0:
            fusion_verdict = f"{regime_lbl} vs {oi_t[:4]} OI (DIVERGENCE)"
            fusion_tone = "warn"
        else:
            fusion_verdict = f"OI: {oi_t}"
            fusion_tone = "chop"
    else:
        fusion_verdict = regime_lbl
        fusion_tone = "bull" if dir_state == 1 else ("bear" if dir_state == -1 else "chop")

    trade_summary = _simulate_intraday_trades(out_bars, signals)
    confirmed_cnt = sum(1 for s in signals if s["grade"] == "CONFIRMED")
    return {
        "ok": True,
        "today_iso": today_iso,
        "bars": out_bars,
        "signals": signals,
        "zigzag": zigzag_pts,
        "oi_walls": oi_walls or {},
        "trade_summary": trade_summary,
        "summary": {
            "status": "ACTIVE",
            "regime": regime_lbl,
            "dir": dir_state,
            "last_signal": signals[-1] if signals else None,
            "total_signals": len(signals),
            "confirmed_signals": confirmed_cnt,
            "fusion_verdict": fusion_verdict,
            "fusion_tone": fusion_tone,
            "rsi14": last_bar["rsi14"] if last_bar else None,
            "ema21": last_bar["ema21"] if last_bar else None,
            "ema50": last_bar["ema50"] if last_bar else None,
            "vwap": last_bar["vwap"] if last_bar else None,
        },
    }
