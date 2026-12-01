@echo off
cd /d "%~dp0"
if "%ANTHROPIC_API_KEY%"=="" set /p ANTHROPIC_API_KEY=Paste your Anthropic API key and press Enter: 
python -m pip install -r requirements.txt
echo.
python extract_invoices.py samples\invoices --mode auto
echo.
start "" "output\invoices.xlsx"
pause
