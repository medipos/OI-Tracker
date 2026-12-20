# NSE 5-Min OI Tracker

Live NIFTY Option Chain `Diff (K)` (`(PE OI - CE OI) / 1000`) tracker with:
- Automatic 5-minute NSE polling (`09:15–15:30 IST`) into monthly Excel workbooks (`OI_Tracker_YYYY_MM.xlsx`) with datewise tabs and embedded `Diff (K)` charts.
- Daily standalone Excel archives (`daily_archive/NIFTY_OI_YYYY-MM-DD.xlsx`) with trend classification.
- Multi-device FastAPI web dashboard (`web_viewer.py`, Port `8060`) with TradingView-style right-side scales, crosshair, zoom/pan, Dominant High/Low + CE/PE Blast v9.3 Spot fusion, and 1-month NSE-only backtest.
- Optional Google Sheets live sync (`gsheets_sync.py`).

## Quick Start (Windows)

```powershell
pip install -r requirements.txt
python -u oi_3min_chart.py --symbol NIFTY --interval 300
python -u web_viewer.py
```

Or double-click `run_live_oi.bat` (from the parent workspace containing `.venv\`).

Open **`http://127.0.0.1:8060`** (or your LAN IP on the same Wi-Fi).

## Optional Cloud Web Dashboard (Render / Railway)

Set the start command to:

```bash
uvicorn web_viewer:app --host 0.0.0.0 --port $PORT
```

> Note: GitHub Pages only hosts static HTML/JS and cannot run Python or `xlwings` Excel automation.
