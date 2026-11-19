@echo off
title YCONN – Server Neustart und Verifikation
color 0A

echo.
echo  ============================================================
echo   Schritt 1: Pruefe aktuellen Binding-Zustand
echo  ============================================================
echo.
echo  Aktiver Listener auf Port 8000:
netstat -ano | findstr ":8000"
echo.
echo  --- Erklaerung ---
echo  0.0.0.0:8000  = RICHTIG  (alle Interfaces, Netzwerk erreichbar)
echo  127.0.0.1:8000 = FALSCH  (nur localhost, neu starten noetig)
echo  [leer]         = NICHT GESTARTET
echo.
pause

echo.
echo  ============================================================
echo   Schritt 2: Stoppe laufenden Orchestrator
echo  ============================================================
echo.
for /f "tokens=5" %%a in ('netstat -ano ^| findstr ":8000 " ^| findstr "LISTENING"') do (
    echo  Beende Prozess PID %%a ...
    taskkill /PID %%a /F 2>nul
)
echo  Warte 2 Sekunden...
timeout /t 2 /nobreak >nul

echo.
echo  ============================================================
echo   Schritt 3: Firewall-Regeln (Python-Executable explizit)
echo  ============================================================
echo.
REM Administratorrechte prüfen
net session >nul 2>&1
if errorlevel 1 (
    echo  WARNUNG: Kein Admin - Firewall-Schritt wird uebersprungen
    goto :START
)
netsh advfirewall firewall delete rule name="YCONN Python Orchestrator" >nul 2>&1
netsh advfirewall firewall add rule ^
  name="YCONN Python Orchestrator" dir=in action=allow ^
  program="%~dp0orchestrator\.venv\Scripts\python.exe" ^
  enable=yes profile=any
echo  Python-Executable Firewall-Regel gesetzt.

netsh advfirewall firewall delete rule name="YCONN Port 8000" >nul 2>&1
netsh advfirewall firewall add rule ^
  name="YCONN Port 8000" dir=in protocol=TCP localport=8000 ^
  action=allow profile=any enable=yes
echo  Port 8000 Firewall-Regel gesetzt.
echo.

:START
echo  ============================================================
echo   Schritt 4: Starte Orchestrator mit host 0.0.0.0
echo  ============================================================
echo.
echo  Server-IP-Adressen:
ipconfig | findstr /i "IPv4"
echo.

cd /d "%~dp0orchestrator"
echo  Starte uvicorn auf 0.0.0.0:8000 ...
echo.
".venv\Scripts\python.exe" -m uvicorn main:app --host 0.0.0.0 --port 8000 --log-level info
pause
