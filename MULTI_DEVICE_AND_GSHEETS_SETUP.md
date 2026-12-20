# Multi-Device Live Sharing & 09:13 Auto-Launch Setup Guide

Everything runs from **`c:\Users\omsan\Desktop\Indian SM app\nse_oi_tracker\`** with **`₹0` recurring cost**.

---

## Part 1 — Automatic 09:13 IST Monday–Friday Launch (Already Registered)
- Windows Task Scheduler task **`NSE_OI_Tracker_0913_MonFri`** is scheduled for **`09:13 IST` every Monday–Friday**.
- At `09:13 IST`, as long as your laptop is powered on and logged in, it automatically starts:
  1. **`web_viewer.py` (Port `8060`)** — Multi-device browser dashboard.
  2. **`oi_3min_chart.py`** — Connects to `nseindia.com`, opens/updates **`OI_Tracker_YYYY_MM.xlsx`**, automatically saves each trading day's standalone Excel file inside **`daily_archive\NIFTY_OI_YYYY-MM-DD.xlsx`** (`Diff (K)` chart + `Trend` column) every **5 minutes (`09:15`–`15:30 IST`)**, and pushes to Google Sheets once configured.

*(Note: Windows sleep prevents scheduled tasks from waking a closed lid unless Wake Timers / laptop power stays on before `09:13 IST`.)*

---

## Part 2 — Share Live on Another Laptop or Phone (2 Ways)

### Method A: Multi-Device Browser Viewer (Same Wi-Fi — Zero Setup!)
1. Start the viewer (`run_live_oi.bat` starts it automatically, or double-click `run_viewer_only.bat`).
2. On your **other laptop or phone** connected to the **same Wi-Fi (`Sanas`)**, open Chrome / Safari and go to:
   - **`http://<YOUR-LAN-IP>:8060`** (the exact Share URL printed in the header bar on your main laptop, e.g. `http://192.168.1.2:8060`).
3. It shows **ONLY today's live `Diff (K)` chart** (previous days are automatically removed daily), live **Bullish / Bearish / Choppy** trend zones, **Full Screen** toggle (`F` key), **Download Excel (.xlsx)** for today + saved daily Excel archives, and auto-refreshes every **15 seconds**.
4. **If the second laptop can't reach `:8060`:** Windows Defender Firewall may block inbound Python on Port `8060`. Run PowerShell **as Administrator** once:
   ```powershell
   New-NetFirewallRule -DisplayName "NSE OI Viewer 8060" -Direction Inbound -Protocol TCP -LocalPort 8060 -Action Allow -Profile Private
   ```
5. **Want access outside your home Wi-Fi (office / mobile data)?**
   Install free **Tailscale** (`tailscale.com`) on both laptops/phone -> open `http://<tailscale-ip>:8060` securely from anywhere in the world!

---

### Method B: Google Sheets Live Sync (Works Anywhere + Auto-Updating Phone App!)
Because Google Sheets runs in Google's cloud, sharing the Google Sheet link works on **any laptop or phone anywhere** with zero local network setup. Follow these exact 6 steps once (`₹0`):

1. **Create a Google Cloud Project (`₹0`, 1 minute):**
   - Go to [Google Cloud Console](https://console.cloud.google.com/) -> click **Select a project -> New Project** -> name it `NSE-OI-Tracker` -> Create.
2. **Enable 2 APIs (`₹0`):**
   - Search and enable **Google Sheets API**.
   - Search and enable **Google Drive API**.
3. **Create a Service Account Key (`google_credentials.json`):**
   - Go to **IAM & Admin -> Service Accounts -> + Create Service Account** (name: `oi-sync-bot`) -> Done.
   - Click the created service account -> **Keys tab -> Add Key -> Create new key -> JSON -> Create**.
   - Move/rename that downloaded JSON file to:
     `c:\Users\omsan\Desktop\Indian SM app\nse_oi_tracker\google_credentials.json`
4. **Create & Share Your Google Sheet (Important — avoids Drive quota error!):**
   - Open the JSON file with Notepad and copy the **`"client_email"`** value (looks like `oi-sync-bot@nse-oi-tracker-....iam.gserviceaccount.com`).
   - Open [Google Sheets](https://sheets.google.com/) in your browser -> create a **Blank Spreadsheet** named e.g. `NIFTY Live OI Tracker`.
   - Click **Share** (top right) -> paste that **`client_email`** -> set role to **Editor** -> click **Send** (uncheck Notify if prompted).
5. **Connect URL to `gsheets_config.json`:**
   - Open `c:\Users\omsan\Desktop\Indian SM app\nse_oi_tracker\gsheets_config.json`.
   - Paste your Google Sheet browser URL into `"spreadsheet_url"` (or per-month URLs under `"monthly_spreadsheets": {"2026_12": "https://..."}`).
6. **Initialize & Push Historical + Live Data Once:**
   - Run in terminal inside `c:\Users\omsan\Desktop\Indian SM app`:
     ```powershell
     .\.venv\Scripts\python.exe nse_oi_tracker\gsheets_sync.py --init
     ```
   - This pushes `Live_OI`, `Daily_Summary`, and every date sheet (`14-Dec-2026` through `17-Dec-2026`) with native Google Sheets **`Diff (K)` (`(PE OI - CE OI) / 1000`)** charts!
   - From then on, `oi_3min_chart.py` syncs **every 5-minute tick (`300s`)** to both Excel **and** Google Sheets automatically!
