@echo off
REM Run the command-line backtest (scripts/station_analysis.py)
REM You can pass CLI arguments directly, e.g.:
REM   4-Run-Backtest.bat --xlsx data\your_price.xlsx --capacity 400 --power 200
REM Results (CSV/PNG/HTML) are saved into the "output" folder.
cd /d "%~dp0"
python scripts/station_analysis.py %*
pause
