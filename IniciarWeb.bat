@echo off
cd /d "%~dp0"
if not exist .venv\Scripts\python.exe py -3 -m venv .venv
if errorlevel 1 goto erro
.venv\Scripts\python.exe web_app.py
if errorlevel 1 goto erro
exit /b
:erro
echo Nao foi possivel iniciar o app web.
pause
