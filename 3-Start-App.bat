@echo off
REM Start the interactive web app (Streamlit) from the repository root
cd /d "%~dp0"
python -m streamlit run scripts/price_trading_app.py
pause
