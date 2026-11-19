@echo off
REM YCONN Orchestrator – stiller Wrapper fuer Task Scheduler / Autostart
REM Kein sichtbares Fenster, kein Benutzereingriff noetig.
cd /d "%~dp0"
REM ----- Pruefen, ob bereits eine Instanz auf Port 8000 laeuft (still, kein Fenster) -----
powershell -NoProfile -Command "(Test-NetConnection -ComputerName localhost -Port 8000 -WarningAction SilentlyContinue).TcpTestSucceeded" | findstr /i "True" >nul
if not errorlevel 1 exit /b 0
if not exist ".venv\Scripts\python.exe" (
    python -m venv .venv
    .venv\Scripts\python.exe -m pip install -q --upgrade pip
    .venv\Scripts\python.exe -m pip install -q -r requirements.txt
)
.venv\Scripts\python.exe -m uvicorn main:app --host 0.0.0.0 --port 8000 --workers 2
