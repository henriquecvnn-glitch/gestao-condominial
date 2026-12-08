@echo off
cd /d "%~dp0"
if not exist .venv\Scripts\python.exe py -3 -m venv .venv
if errorlevel 1 goto erro
echo.
echo O app sera acessivel por outros computadores da mesma rede.
echo A porta usada e 8765. Se o Windows perguntar sobre o Firewall,
echo permita o acesso em redes privadas.
echo.
.venv\Scripts\python.exe web_app.py
if errorlevel 1 goto erro
exit /b
:erro
echo Nao foi possivel iniciar o app web.
pause
