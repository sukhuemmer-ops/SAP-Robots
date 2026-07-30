@echo off
title YCONN - Pakete installieren
color 0A
echo.
echo  ==================================================
echo   YCONN - Fehlende Python-Pakete installieren
echo  ==================================================
echo.
echo  Installiere alle Pakete aus orchestrator\requirements.txt...
echo.

cd /d "%~dp0"
pip install -r orchestrator\requirements.txt

echo.
if errorlevel 1 (
    color 0C
    echo  FEHLER beim Installieren! Bitte pruefen Sie die Fehlermeldung oben.
) else (
    echo  ✓ Alle Pakete erfolgreich installiert!
    echo.
    echo  Bitte den Orchestrator neu starten (DEV starten.bat).
)
echo.
pause
