"""Google Sheets Live Sync Adapter for NSE 5-Min OI Tracker (gspread + native Diff (K) chart)."""
from __future__ import annotations

import argparse
import datetime
import json
import os
import sys

os.environ.setdefault("OPENBLAS_NUM_THREADS", "1")
os.environ.setdefault("OMP_NUM_THREADS", "1")

import gspread
from google.oauth2.service_account import Credentials
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
CONFIG_PATH = os.path.join(HERE, "gsheets_config.json")

SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive",
]

_CACHED_CLIENT = None
_CACHED_SHEETS: dict[str, gspread.Spreadsheet] = {}
_NOTICE_PRINTED = False


def load_gsheets_config(config_path: str = CONFIG_PATH) -> dict:
    if not os.path.exists(config_path):
        return {"enabled": False, "credentials_file": "google_credentials.json", "spreadsheet_url": "", "monthly_spreadsheets": {}}
    try:
        with open(config_path, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {"enabled": False}


def get_gsheets_status(dt: datetime.date | datetime.datetime | None = None, config_path: str = CONFIG_PATH) -> dict:
    cfg = load_gsheets_config(config_path)
    if not cfg.get("enabled", True):
        return {"configured": False, "reason": "disabled", "url": ""}
    cred_rel = cfg.get("credentials_file") or "google_credentials.json"
    cred_path = cred_rel if os.path.isabs(cred_rel) else os.path.join(os.path.dirname(config_path), cred_rel)
    if not os.path.exists(cred_path):
        return {"configured": False, "reason": "missing_credentials_json", "cred_path": cred_path, "url": ""}
    d = dt or datetime.datetime.now()
    ym = d.strftime("%Y_%m")
    target = (cfg.get("monthly_spreadsheets") or {}).get(ym) or cfg.get("spreadsheet_url") or ""
    target = str(target).strip()
    if not target:
        return {"configured": False, "reason": "missing_spreadsheet_url", "cred_path": cred_path, "url": ""}
    return {"configured": True, "cred_path": cred_path, "target": target, "url": target if target.startswith("http") else f"https://docs.google.com/spreadsheets/d/{target}"}


def _get_spreadsheet(status: dict) -> gspread.Spreadsheet:
    global _CACHED_CLIENT
    cred_path = status["cred_path"]
    target = status["target"]
    if _CACHED_CLIENT is None:
        creds = Credentials.from_service_account_file(cred_path, scopes=SCOPES)
        _CACHED_CLIENT = gspread.authorize(creds)
    if target not in _CACHED_SHEETS:
        if target.startswith("http://") or target.startswith("https://"):
            _CACHED_SHEETS[target] = _CACHED_CLIENT.open_by_url(target)
        else:
            _CACHED_SHEETS[target] = _CACHED_CLIENT.open_by_key(target)
    return _CACHED_SHEETS[target]


def _ensure_chart_for_worksheet(sh: gspread.Worksheet, title: str, cat_col: int, val_col: int, start_row: int, header_row: int, is_bar: bool = False) -> None:
    """Adds 1 Google Sheets Diff (K) chart onto the worksheet if none exists yet."""
    try:
        meta = sh.spreadsheet.fetch_sheet_metadata({"fields": "sheets(properties.sheetId,charts.chartId)"})
        for s_info in meta.get("sheets", []):
            if s_info.get("properties", {}).get("sheetId") == sh.id and s_info.get("charts"):
                return  # Chart already present; Google Sheets auto-expands with full column references
        end_row = 1000
        chart_type = "COLUMN" if is_bar else "LINE"
        req = {
            "requests": [
                {
                    "addChart": {
                        "chart": {
                            "spec": {
                                "title": title,
                                "basicChart": {
                                    "chartType": chart_type,
                                    "legendPosition": "RIGHT_LEGEND",
                                    "headerCount": 1,
                                    "domains": [
                                        {
                                            "domain": {
                                                "sourceRange": {
                                                    "sources": [
                                                        {
                                                            "sheetId": sh.id,
                                                            "startRowIndex": header_row - 1,
                                                            "endRowIndex": end_row,
                                                            "startColumnIndex": cat_col,
                                                            "endColumnIndex": cat_col + 1,
                                                        }
                                                    ]
                                                }
                                            }
                                        }
                                    ],
                                    "series": [
                                        {
                                            "series": {
                                                "sourceRange": {
                                                    "sources": [
                                                        {
                                                            "sheetId": sh.id,
                                                            "startRowIndex": header_row - 1,
                                                            "endRowIndex": end_row,
                                                            "startColumnIndex": val_col,
                                                            "endColumnIndex": val_col + 1,
                                                        }
                                                    ]
                                                }
                                            },
                                            "targetAxis": "LEFT_AXIS",
                                        }
                                    ],
                                },
                            },
                            "position": {
                                "overlayPosition": {
                                    "anchorCell": {"sheetId": sh.id, "rowIndex": 1, "columnIndex": max(cat_col, val_col) + 3},
                                    "widthPixels": 760,
                                    "heightPixels": 400,
                                }
                            },
                        }
                    }
                }
            ]
        }
        sh.spreadsheet.batch_update(req)
    except Exception:
        pass


def _seed_live_oi_from_excel(ws: gspread.Worksheet, excel_path: str) -> None:
    if not excel_path or not os.path.exists(excel_path):
        return
    wb = openpyxl.load_workbook(excel_path, read_only=True, data_only=True)
    if "Live_OI" not in wb.sheetnames:
        wb.close()
        return
    ex_sh = wb["Live_OI"]
    rows = []
    for idx, r in enumerate(ex_sh.iter_rows(values_only=True), start=1):
        if not any(v is not None for v in r):
            continue
        if idx == 1:
            rows.append([str(c or "") for c in r[:12]])
        else:
            d_val = r[11]
            d_str = d_val.strftime("%Y-%m-%d") if isinstance(d_val, (datetime.date, datetime.datetime)) else str(d_val or "")
            rows.append([
                str(r[0] or ""),
                float(r[1] or 0.0),
                int(round(float(r[2] or 0))),
                int(round(float(r[3] or 0))),
                int(round(float(r[4] or 0))),
                int(round(float(r[5] or 0))),
                f"=F{idx}-E{idx}",
                f"=D{idx}-C{idx}",
                f"=(D{idx}-C{idx})/1000",
                f"=IF(C{idx}>0,ROUND(D{idx}/C{idx},3),0)",
                f'=IF(H{idx}>0,"BULLISH (PE>CE)",IF(H{idx}<0,"BEARISH (CE>PE)","NEUTRAL"))',
                d_str,
            ])
    wb.close()
    if rows:
        ws.update(range_name="A1", values=rows, value_input_option="USER_ENTERED")


def _seed_date_sheet_from_excel(ws: gspread.Worksheet, excel_path: str, sh_name: str, d_date: datetime.date) -> None:
    headers_block = [
        ["Date", d_date.strftime("%Y-%m-%d"), "", "Interval", "5 Minutes", "", ""],
        ["", "Time", "CE OI", "PE OI", "Total OI Diff (PE - CE)", "Diff (K)", "Spot"],
    ]
    rows = list(headers_block)
    if excel_path and os.path.exists(excel_path):
        wb = openpyxl.load_workbook(excel_path, read_only=True, data_only=True)
        if sh_name in wb.sheetnames:
            ex_sh = wb[sh_name]
            for idx, r in enumerate(ex_sh.iter_rows(values_only=True), start=1):
                if idx <= 2 or not r or r[1] is None or r[2] is None or r[3] is None:
                    continue
                rn = len(rows) + 1
                rows.append([
                    "",
                    str(r[1]),
                    int(round(float(r[2]))),
                    int(round(float(r[3]))),
                    f"=D{rn}-C{rn}",
                    f"=(D{rn}-C{rn})/1000",
                    float(r[6]) if len(r) > 6 and r[6] is not None else "",
                ])
        wb.close()
    ws.update(range_name="A1", values=rows, value_input_option="USER_ENTERED")


def _get_or_create_ws(ss: gspread.Spreadsheet, title: str, rows: int = 1000, cols: int = 14) -> tuple[gspread.Worksheet, bool]:
    try:
        return ss.worksheet(title), False
    except gspread.WorksheetNotFound:
        return ss.add_worksheet(title=title, rows=rows, cols=cols), True


def sync_tick_to_gsheets(snap: dict, excel_path: str | None = None, config_path: str = CONFIG_PATH) -> dict:
    """Pushes a live 5-minute snapshot to Google Sheets (Live_OI + separate DD-MMM-YYYY sheet)."""
    global _NOTICE_PRINTED
    status = get_gsheets_status(snap.get("nse_dt"), config_path=config_path)
    if not status["configured"]:
        if not _NOTICE_PRINTED:
            print(f"[GSHEETS] Skipped ({status.get('reason')}). Follow MULTI_DEVICE_AND_GSHEETS_SETUP.md to enable.")
            _NOTICE_PRINTED = True
        return {"ok": False, "skipped": True, "reason": status.get("reason")}

    try:
        ss = _get_spreadsheet(status)
        nse_dt = snap["nse_dt"].replace(tzinfo=None, second=0, microsecond=0)
        nse_lbl = nse_dt.strftime("%d-%b %H:%M")
        sh_date_name = nse_dt.strftime("%d-%b-%Y")
        t_lbl = nse_dt.strftime("%H:%M")

        # 1. Live_OI worksheet
        ws_live, _ = _get_or_create_ws(ss, "Live_OI")
        col_a = ws_live.col_values(1)
        if len(col_a) <= 1:
            if excel_path and os.path.exists(excel_path):
                _seed_live_oi_from_excel(ws_live, excel_path)
                col_a = ws_live.col_values(1)
            if len(col_a) == 0:
                ws_live.update(
                    range_name="A1",
                    values=[["Time", "Spot Price", "Total CE OI", "Total PE OI", "CE OI Change", "PE OI Change", "Chg Diff (PE - CE)", "Total OI Diff (PE - CE)", "Total Diff (K)", "PCR", "Bias", "Date"]],
                    value_input_option="USER_ENTERED",
                )
                col_a = ["Time"]

        last_r = len(col_a)
        target_r = last_r if (last_r >= 2 and str(col_a[-1]).strip() == nse_lbl) else (last_r + 1)
        live_row_vals = [
            nse_lbl,
            float(snap["spot"]),
            int(snap["ce_oi"]),
            int(snap["pe_oi"]),
            int(snap["ce_chg"]),
            int(snap["pe_chg"]),
            f"=F{target_r}-E{target_r}",
            f"=D{target_r}-C{target_r}",
            f"=(D{target_r}-C{target_r})/1000",
            f"=IF(C{target_r}>0,ROUND(D{target_r}/C{target_r},3),0)",
            f'=IF(H{target_r}>0,"BULLISH (PE>CE)",IF(H{target_r}<0,"BEARISH (CE>PE)","NEUTRAL"))',
            nse_dt.strftime("%Y-%m-%d"),
        ]
        ws_live.update(range_name=f"A{target_r}:L{target_r}", values=[live_row_vals], value_input_option="USER_ENTERED")
        _ensure_chart_for_worksheet(ws_live, "NIFTY Diff (K) [(PE OI - CE OI) / 1000] | 5-Min Live", cat_col=0, val_col=8, start_row=2, header_row=1)

        # 2. Separate sheet per date (DD-MMM-YYYY)
        ws_day, day_created = _get_or_create_ws(ss, sh_date_name)
        col_b = ws_day.col_values(2)
        if day_created or len(col_b) < 2:
            _seed_date_sheet_from_excel(ws_day, excel_path or "", sh_date_name, nse_dt.date())
            col_b = ws_day.col_values(2)

        d_last = max(2, len(col_b))
        d_target = d_last if (d_last >= 3 and str(col_b[-1]).strip() == t_lbl) else (d_last + 1)
        day_vals = [
            t_lbl,
            int(snap["ce_oi"]),
            int(snap["pe_oi"]),
            f"=D{d_target}-C{d_target}",
            f"=(D{d_target}-C{d_target})/1000",
            float(snap["spot"]),
        ]
        ws_day.update(range_name=f"B{d_target}:G{d_target}", values=[day_vals], value_input_option="USER_ENTERED")
        _ensure_chart_for_worksheet(ws_day, f"Diff (K) [(PE OI - CE OI) / 1000] — {sh_date_name}", cat_col=1, val_col=5, start_row=3, header_row=2)

        return {"ok": True, "url": ss.url, "live_row": target_r, "date_sheet": sh_date_name, "date_row": d_target}
    except Exception as exc:
        print(f"[GSHEETS WARN] Sync error: {exc}")
        return {"ok": False, "error": str(exc)}


def sync_full_workbook_to_gsheets(excel_path: str, config_path: str = CONFIG_PATH) -> dict:
    """Seeds all existing date sheets, Daily_Summary & Live_OI from OI_Tracker_YYYY_MM.xlsx into Google Sheets."""
    status = get_gsheets_status(config_path=config_path)
    if not status["configured"]:
        return {"ok": False, "error": f"Google Sheets not configured ({status.get('reason')})."}
    if not os.path.exists(excel_path):
        return {"ok": False, "error": f"{excel_path} not found."}

    ss = _get_spreadsheet(status)
    ws_live, _ = _get_or_create_ws(ss, "Live_OI")
    _seed_live_oi_from_excel(ws_live, excel_path)
    _ensure_chart_for_worksheet(ws_live, "NIFTY Total OI Difference (PE OI - CE OI) | 3-Min Live", cat_col=0, val_col=7, start_row=2, header_row=1)

    wb = openpyxl.load_workbook(excel_path, read_only=True, data_only=True)
    synced_tabs = ["Live_OI"]
    for name in wb.sheetnames:
        if name in ("Live_OI", "Lot_Calc"):
            continue
        if name == "Daily_Summary":
            ws_s, _ = _get_or_create_ws(ss, "Daily_Summary")
            ex_s = wb["Daily_Summary"]
            s_rows = []
            for idx, r in enumerate(ex_s.iter_rows(values_only=True), start=1):
                if not any(v is not None for v in r):
                    continue
                if idx == 1:
                    s_rows.append([str(c or "") for c in r[:10]])
                else:
                    s_rows.append([
                        str(r[0] or ""),
                        float(r[1] or 0.0),
                        int(round(float(r[2] or 0))),
                        int(round(float(r[3] or 0))),
                        f"=D{idx}-C{idx}",
                        f"=(D{idx}-C{idx})/1000",
                        f"=IF(C{idx}>0,ROUND(D{idx}/C{idx},3),0)",
                        float(r[7] or 0.0),
                        float(r[8] or 0.0),
                        f'=IF(E{idx}>0,"BULLISH (PE>CE)",IF(E{idx}<0,"BEARISH (CE>PE)","NEUTRAL"))',
                    ])
            if s_rows:
                ws_s.update(range_name="A1", values=s_rows, value_input_option="USER_ENTERED")
                _ensure_chart_for_worksheet(ws_s, "Closing Diff (K) [(PE OI - CE OI) / 1000] Across Dates", cat_col=0, val_col=5, start_row=2, header_row=1, is_bar=True)
            synced_tabs.append("Daily_Summary")
            continue

        # Date sheet
        try:
            d_obj = datetime.datetime.strptime(name, "%d-%b-%Y").date()
        except Exception:
            continue
        ws_d, _ = _get_or_create_ws(ss, name)
        _seed_date_sheet_from_excel(ws_d, excel_path, name, d_obj)
        _ensure_chart_for_worksheet(ws_d, f"Diff (K) [(PE OI - CE OI) / 1000] — {name}", cat_col=1, val_col=5, start_row=3, header_row=2)
        synced_tabs.append(name)

    wb.close()
    print(f"[GSHEETS INIT] Synced tabs {synced_tabs} -> {ss.url}")
    return {"ok": True, "url": ss.url, "tabs": synced_tabs}


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Google Sheets Sync Setup / Full Push")
    parser.add_argument("--init", action="store_true", help="Push full current monthly workbook to Google Sheets")
    parser.add_argument("--excel", default=None, help="Path to OI_Tracker_YYYY_MM.xlsx")
    args = parser.parse_args()
    if args.init:
        from setup_tracker import monthly_workbook_path
        ex = args.excel or monthly_workbook_path(HERE)
        res = sync_full_workbook_to_gsheets(ex)
        print(res)
        if not res.get("ok"):
            sys.exit(1)
    else:
        print(json.dumps(get_gsheets_status(), indent=2))
