@echo off
setlocal

set "BASE=%~dp0"
cd /d "%BASE%"

"%BASE%.venv\Scripts\python.exe" "%BASE%Leitor_Email_FaturasMultas.py" >> "%BASE%Disparador_FaturasMultas.log" 2>&1

exit /b %errorlevel%
