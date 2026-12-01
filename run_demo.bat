@echo off
cd /d "%~dp0"
echo Installing requirements...
python -m pip install -r requirements.txt
echo.
python extract_invoices.py samples\invoices
echo.
start "" "output\invoices.xlsx"
pause
