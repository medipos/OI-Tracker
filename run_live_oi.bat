@echo off
cd /d "%~dp0\.."
set OPENBLAS_NUM_THREADS=1
set OMP_NUM_THREADS=1
set MKL_NUM_THREADS=1

echo [1/2] Checking Multi-Device Web Viewer on Port 8060...
".venv\Scripts\python.exe" -c "import socket,sys; s=socket.socket(); s.settimeout(0.4); rc=s.connect_ex(('127.0.0.1',8060)); s.close(); sys.exit(0 if rc==0 else 1)"
if %errorlevel% neq 0 (
    echo Launching Multi-Device Browser Viewer on http://192.168.x.x:8060 ...
    start "OI_MultiDevice_Viewer_8060" /MIN cmd /c "cd /d ""%CD%"" && set OPENBLAS_NUM_THREADS=1 && "".venv\Scripts\python.exe"" -u ""nse_oi_tracker\web_viewer.py"""
    timeout /t 2 >nul
) else (
    echo Multi-Device Web Viewer already running on Port 8060.
)

echo [2/2] Launching NIFTY 5-Minute Live NSE -> Excel + Google Sheets Tracker...
".venv\Scripts\python.exe" -u "nse_oi_tracker\oi_3min_chart.py" --symbol NIFTY --interval 300
pause
