@echo off
echo ==========================================
echo  MS Enterprises - PO Analytics Platform
echo ==========================================
echo.

cd /d "%~dp0"

echo [1/3] Initializing database...
python database.py

echo [2/3] Processing PDFs...
python processor.py "%~dp0.."

echo [3/3] Launching Dashboard...
echo.
echo  Dashboard will open at: http://localhost:8501
echo  Press Ctrl+C to stop
echo.
python -m streamlit run dashboard.py --server.port 8501
