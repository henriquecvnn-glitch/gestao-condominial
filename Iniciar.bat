@echo off
cd /d "%~dp0"
if not exist .venv\Scripts\python.exe py -3 -m venv .venv
if errorlevel 1 goto erro
.venv\Scripts\python.exe -m pip install pymupdf openpyxl playwright pywin32
if errorlevel 1 goto erro
.venv\Scripts\python.exe -m playwright install chromium
if errorlevel 1 goto erro
.venv\Scripts\python.exe app.py
if errorlevel 1 goto erro
exit /b
:erro
echo Verifique Python, internet e permissoes de TI.
pause
