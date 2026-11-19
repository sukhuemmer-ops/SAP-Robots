@echo off
title YCONN – Netzwerk-Diagnose und Fix
color 0B

echo.
echo  ============================================================
echo   YCONN – Netzwerk-Diagnose und Firewall-Fix
echo   Bitte als ADMINISTRATOR ausfuehren!
echo  ============================================================
echo.

REM === Administratorrechte prüfen ===
net session >nul 2>&1
if errorlevel 1 (
    echo  FEHLER: Rechtsklick auf diese .bat und "Als Administrator ausfuehren"!
    echo.
    pause
    exit /b 1
)

echo  [1/5] Aktuelle Server-IP-Adressen:
echo  ------------------------------------------------------------
ipconfig | findstr /i "IPv4"
echo.

echo  [2/5] Pruefe ob Orchestrator auf Port 8000 lauscht:
echo  ------------------------------------------------------------
netstat -an | findstr ":8000"
echo.
echo  SOLL-Zustand: "0.0.0.0:8000" oder ":::8000" (alle Interfaces)
echo  IST-Problem:  "127.0.0.1:8000" = nur localhost, Netzwerk gesperrt
echo.

echo  [3/5] Loesche und erstelle Firewall-Regeln neu:
echo  ------------------------------------------------------------
netsh advfirewall firewall delete rule name="YCONN Orchestrator Port 8000" >nul 2>&1
netsh advfirewall firewall delete rule name="YCONN Bridge Port 8765" >nul 2>&1

netsh advfirewall firewall add rule ^
  name="YCONN Orchestrator Port 8000" ^
  dir=in protocol=TCP localport=8000 action=allow ^
  profile=any description="YCONN SAP Finance Robots - Orchestrator API"

netsh advfirewall firewall add rule ^
  name="YCONN Bridge Port 8765" ^
  dir=in protocol=TCP localport=8765 action=allow ^
  profile=any description="YCONN SAP Finance Robots - SAP Bridge"

echo  Firewall-Regeln aktualisiert (profile=any).
echo.

echo  [4/5] Pruefe Windows Firewall Status:
echo  ------------------------------------------------------------
netsh advfirewall show allprofiles state | findstr /i "State\|Zustand\|Status"
echo.

echo  [5/5] Verifiziere neue Firewall-Regeln:
echo  ------------------------------------------------------------
netsh advfirewall firewall show rule name="YCONN Orchestrator Port 8000" | findstr /i "Action\|Profile\|LocalPort\|Aktion\|Profil"
echo.

echo  ============================================================
echo   NAECHSTE SCHRITTE:
echo.
echo   Wenn [2/5] "127.0.0.1:8000" zeigt:
echo   → Orchestrator stoppen (Strg+C im Orchestrator-Fenster)
echo   → "Orchestrator starten.bat" neu starten
echo   → Diese Diagnose nochmal ausfuehren
echo.
echo   Wenn [2/5] "0.0.0.0:8000" zeigt:
echo   → Firewall ist jetzt offen (profile=any)
echo   → Test vom Client: https://10.56.193.11:8000/cockpit/login.html
echo.
echo   Wenn Firewall in [4/5] "OFF" zeigt:
echo   → Windows-Firewall ist komplett deaktiviert, kein Problem
echo  ============================================================
echo.
pause
