@echo off
REM ============================================================
REM  YCONN AI Offline — Installations-Skript
REM  Ausfuehren als normaler Benutzer (kein Admin noetig)
REM ============================================================

echo.
echo ========================================
echo  YCONN AI Offline — Installation
echo ========================================
echo.

REM ── 1. Python-Pakete installieren ──────────────────────────
echo [1/3] Installiere Python-Pakete (chromadb + sentence-transformers)...
echo       (Erster Download: ~1-2 GB, dauert einige Minuten)
echo.

cd /d "%~dp0orchestrator"

if exist ".venv\Scripts\activate.bat" (
    call .venv\Scripts\activate.bat
    pip install -r requirements_ai.txt
) else (
    pip install -r requirements_ai.txt
)

if %ERRORLEVEL% NEQ 0 (
    echo.
    echo [FEHLER] pip install fehlgeschlagen.
    echo Bitte pruefen Sie Ihre Python- / pip-Installation.
    pause
    exit /b 1
)

echo.
echo [OK] Python-Pakete installiert.

REM ── 2. Ollama-Status pruefen ────────────────────────────────
echo.
echo [2/3] Pruefe Ollama...

ollama --version >nul 2>&1
if %ERRORLEVEL% NEQ 0 (
    echo.
    echo [HINWEIS] Ollama ist nicht installiert oder nicht im PATH.
    echo.
    echo Bitte Ollama installieren:
    echo   1. https://ollama.ai aufrufen
    echo   2. "Download for Windows" klicken
    echo   3. Installer ausfuehren
    echo   4. Dieses Skript erneut ausfuehren
    echo.
    pause
    exit /b 0
)

echo [OK] Ollama ist installiert.

REM ── 3. Empfohlenes Modell laden ─────────────────────────────
echo.
echo [3/3] Lade empfohlenes Coding-Modell (qwen2.5-coder:7b, ~4.7 GB)...
echo       Dieser Schritt kann 5-15 Minuten dauern (einmalig).
echo.

ollama pull qwen2.5-coder:7b

if %ERRORLEVEL% NEQ 0 (
    echo.
    echo [WARNUNG] Modell konnte nicht geladen werden.
    echo Bitte stellen Sie sicher, dass Ollama laueft:
    echo   ollama serve
    echo Dann erneut: ollama pull qwen2.5-coder:7b
) else (
    echo.
    echo [OK] Modell geladen.
)

echo.
echo ========================================
echo  Installation abgeschlossen!
echo.
echo  Naechste Schritte:
echo    1. Ollama starten:   ollama serve
echo    2. YCONN starten:    Orchestrator starten.bat
echo    3. AI oeffnen:       https://localhost:8000/cockpit/ai-chat.html
echo.
echo  Beim ersten Start bitte "Codebase indexieren" klicken,
echo  damit der AI-Assistent den YCONN-Code kennt.
echo ========================================
echo.
pause
