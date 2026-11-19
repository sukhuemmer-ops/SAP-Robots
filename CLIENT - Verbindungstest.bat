@echo off
title YCONN – Verbindungstest vom Client
color 0E

set SERVER=10.56.193.11
set PORT=8000

echo.
echo  ============================================================
echo   YCONN Client-Verbindungstest
echo   Ziel: %SERVER%:%PORT%
echo  ============================================================
echo.

echo  [1] Meine IP-Adresse:
ipconfig | findstr /i "IPv4"
echo.

echo  [2] Ping-Test zu %SERVER% :
ping -n 3 %SERVER%
echo.

echo  [3] TCP Port-Test auf %SERVER%:%PORT% :
powershell -Command "try { $t=New-Object Net.Sockets.TcpClient; $t.Connect('%SERVER%',%PORT%); Write-Host '  VERBINDUNG OK - Port %PORT% ist erreichbar!' -ForegroundColor Green; $t.Close() } catch { Write-Host ('  FEHLER: ' + $_.Exception.InnerException.Message) -ForegroundColor Red }"
echo.

echo  [4] HTTPS-Test (API, selbstsigniertes Zertifikat - siehe gen_cert.py):
powershell -Command "try { [System.Net.ServicePointManager]::ServerCertificateValidationCallback = {$true}; $r=Invoke-WebRequest 'https://%SERVER%:%PORT%/' -TimeoutSec 5 -UseBasicParsing; Write-Host ('  HTTPS OK - Status: ' + $r.StatusCode) -ForegroundColor Green } catch { Write-Host ('  HTTPS FEHLER: ' + $_.Exception.Message) -ForegroundColor Red }"
echo.

echo  ============================================================
echo   Ergebnis:
echo   Ping OK + Port FEHLER  = Windows Firewall blockiert
echo   Ping FEHLER            = Netzwerk-Routing Problem (andere Subnetze)
echo   Port OK + HTTP FEHLER  = Orchestrator-Konfigurationsfehler
echo   Alles OK               = Im Browser oeffnen:
echo   https://%SERVER%:%PORT%/cockpit/login.html
echo  ============================================================
echo.
pause
