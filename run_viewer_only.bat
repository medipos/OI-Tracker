@echo off
cd /d "%~dp0\.."
set OPENBLAS_NUM_THREADS=1
set OMP_NUM_THREADS=1
set MKL_NUM_THREADS=1
".venv\Scripts\python.exe" -u "nse_oi_tracker\web_viewer.py"
pause
