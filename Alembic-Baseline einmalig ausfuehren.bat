@echo off
REM ============================================================
REM  YCONN - Alembic-Baseline EINMALIG ausfuehren
REM  ============================================================
REM  Fuehrt dieses Skript NUR EINMAL aus, NACHDEM Orchestrator und
REM  Bridge gestoppt wurden (wie beim Passwort-Fix im Nov. 2026).
REM
REM  Was es macht:
REM   1. Stellt sicher, dass "alembic" und "cryptography" installiert sind
REM      (orchestrator/requirements.txt wurde dafuer ergaenzt).
REM   2. Legt EINE leere "Baseline"-Revision an (kein CREATE/ALTER TABLE -
REM      der bestehende DB-Stand bleibt komplett unveraendert).
REM   3. Markiert die Datenbank als "auf dem Stand dieser Baseline"
REM      (alembic stamp head) - OHNE irgendeine SQL-Anweisung auszufuehren.
REM
REM  Danach: Orchestrator ganz normal neu starten. Ab sofort laeuft jede
REM  NEUE Schema-Aenderung ueber "alembic revision --autogenerate" +
REM  "alembic upgrade head" (siehe README.md, Abschnitt "Sicherheit").
REM
REM  Sicher mehrfach ausfuehrbar: "alembic stamp head" ist idempotent,
REM  schlimmstenfalls entsteht eine zusaetzliche leere Baseline-Datei,
REM  die man in orchestrator\migrations\versions\ wieder loeschen kann.
REM ============================================================
color 0B
title YCONN - Alembic-Baseline einmalig ausfuehren

echo.
echo  ============================================================
echo   YCONN - Alembic-Baseline einmalig ausfuehren
echo  ============================================================
echo.
echo  WICHTIG: Orchestrator und Bridge sollten jetzt GESTOPPT sein
echo  (Strg+C in den jeweiligen Fenstern), genau wie beim Passwort-Fix.
echo.
set /p "CONFIRM=Dienste sind gestoppt - fortfahren? (J/N): "
if /i not "%CONFIRM%"=="J" (
    echo Abgebrochen.
    pause
    exit /b 0
)

cd /d "%~dp0orchestrator"

echo.
echo  [1/3] Pruefe/installiere alembic + cryptography ...
".venv\Scripts\python.exe" -m pip show alembic >nul 2>nul
if errorlevel 1 (
    ".venv\Scripts\python.exe" -m pip install -r requirements.txt -q
) else (
    ".venv\Scripts\python.exe" -m pip install alembic cryptography -q
)

echo.
echo  [2/3] Lege leere Baseline-Revision an ...
".venv\Scripts\python.exe" -m alembic revision -m "baseline - bestehender Stand vor Alembic-Einfuehrung"
if errorlevel 1 (
    echo  FEHLER beim Anlegen der Baseline-Revision!
    pause
    exit /b 1
)

echo.
echo  [3/3] Markiere Datenbank als auf dem Stand dieser Baseline ...
".venv\Scripts\python.exe" -m alembic stamp head
if errorlevel 1 (
    echo  FEHLER bei "alembic stamp head"!
    pause
    exit /b 1
)

echo.
echo  ============================================================
echo   OK - Alembic-Baseline gesetzt.
echo   Orchestrator und Bridge koennen jetzt wie gewohnt ueber
echo   "PROD starten.bat" / "TEST starten.bat" / "DEV starten.bat"
echo   neu gestartet werden.
echo  ============================================================
echo.
pause
