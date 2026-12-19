import json
import os
import time
from datetime import datetime, timezone, timedelta
import requests

IST = timezone(timedelta(hours=5, minutes=30))
SYMBOLS = ["NIFTY", "BANKNIFTY", "FINNIFTY", "MIDCPNIFTY"]
DATA_DIR = "data"
os.makedirs(DATA_DIR, exist_ok=True)

HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/126.0.0.0 Safari/537.36",
    "Accept-Language": "en-US,en;q=0.9",
    "Accept": "application/json, text/plain, */*",
    "Referer": "https://www.nseindia.com/option-chain",
}


def get_session():
    session = requests.Session()
    session.headers.update(HEADERS)
    session.get("https://www.nseindia.com", timeout=15)
    time.sleep(1.0)
    session.get("https://www.nseindia.com/option-chain", timeout=15)
    return session


def compute_max_pain(strikes):
    if not strikes:
        return 0
    best_strike, min_loss = strikes[0]["strike"], float("inf")
    for cand in strikes:
        k = cand["strike"]
        loss = sum(
            max(0, k - s["strike"]) * s["ceOi"] + max(0, s["strike"] - k) * s["peOi"]
            for s in strikes
        )
        if loss < min_loss:
            min_loss, best_strike = loss, k
    return best_strike


def fetch_symbol(session, symbol, date_str, time_str):
    url = f"https://www.nseindia.com/api/option-chain-indices?symbol={symbol}"
    resp = session.get(url, timeout=20)
    resp.raise_for_status()
    payload = resp.json()

    records = payload.get("records", {})
    spot = float(records.get("underlyingValue", 0))
    expiries = records.get("expiryDates", [])
    nearest_exp = expiries[0] if expiries else ""

    rows = [x for x in records.get("data", []) if x.get("expiryDate") == nearest_exp]
    strikes = []
    tot_ce_oi = tot_pe_oi = tot_ce_chg = tot_pe_chg = 0

    for row in rows:
        ce = row.get("CE") or {}
        pe = row.get("PE") or {}
        ce_oi = int(ce.get("openInterest", 0))
        pe_oi = int(pe.get("openInterest", 0))
        ce_chg = int(ce.get("changeinOpenInterest", 0))
        pe_chg = int(pe.get("changeinOpenInterest", 0))
        tot_ce_oi += ce_oi
        tot_pe_oi += pe_oi
        tot_ce_chg += ce_chg
        tot_pe_chg += pe_chg
        strikes.append({
            "strike": int(row.get("strikePrice", 0)),
            "ceOi": ce_oi,
            "ceChg": ce_chg,
            "ceLtp": float(ce.get("lastPrice", 0)),
            "peOi": pe_oi,
            "peChg": pe_chg,
            "peLtp": float(pe.get("lastPrice", 0)),
        })

    out_path = os.path.join(DATA_DIR, f"{symbol}_{date_str}.json")
    if os.path.exists(out_path):
        with open(out_path, "r", encoding="utf-8") as f:
            day_data = json.load(f)
    else:
        day_data = {
            "symbol": symbol,
            "date": date_str,
            "expiry": nearest_exp,
            "openSpot": spot,
            "intervals": [],
            "strikes": [],
        }

    filtered = payload.get("filtered", {})
    f_ce_oi = int((filtered.get("CE") or {}).get("totOI", 0))
    f_pe_oi = int((filtered.get("PE") or {}).get("totOI", 0))
    if f_ce_oi > 0 and f_pe_oi > 0:
        tot_ce_oi, tot_pe_oi = f_ce_oi, f_pe_oi

    pcr = round(tot_pe_oi / tot_ce_oi, 2) if tot_ce_oi > 0 else 1.0
    oi_diff = tot_pe_oi - tot_ce_oi
    chg_oi_diff = tot_pe_chg - tot_ce_chg
    entry = {
        "time": time_str,
        "spot": round(spot, 2),
        "ceOi": tot_ce_oi,
        "peOi": tot_pe_oi,
        "ceChg": tot_ce_chg,
        "peChg": tot_pe_chg,
        "oiDiff": oi_diff,
        "chgOiDiff": chg_oi_diff,
        "diffK": round(oi_diff / 1000.0, 2),
        "pcr": pcr,
    }

    if not day_data["intervals"] or day_data["intervals"][-1]["time"] != time_str:
        day_data["intervals"].append(entry)
    else:
        day_data["intervals"][-1] = entry

    day_data["strikes"] = sorted(strikes, key=lambda x: x["strike"])
    day_data["maxPain"] = compute_max_pain(day_data["strikes"])

    with open(out_path, "w", encoding="utf-8") as f:
        json.dump(day_data, f, indent=2)


def update_manifest():
    manifest = {sym: [] for sym in SYMBOLS}
    for fname in sorted(os.listdir(DATA_DIR), reverse=True):
        if fname.endswith(".json") and "_" in fname:
            sym, rest = fname.split("_", 1)
            dt = rest.replace(".json", "")
            if sym in manifest:
                manifest[sym].append(dt)
    with open(os.path.join(DATA_DIR, "manifest.json"), "w", encoding="utf-8") as f:
        json.dump({"updatedAt": datetime.now(IST).isoformat(), "dates": manifest}, f, indent=2)


if __name__ == "__main__":
    now = datetime.now(IST)
    date_str = now.strftime("%Y-%m-%d")
    time_str = now.strftime("%H:%M")
    sess = get_session()
    for sym in SYMBOLS:
        try:
            fetch_symbol(sess, sym, date_str, time_str)
            time.sleep(1.5)
        except Exception as err:
            print(f"Error fetching {sym}: {err}")
    update_manifest()
