@echo off
title Teams Verifica Downloader - Setup
color 0B
echo.
echo  ╔══════════════════════════════════════════════════════╗
echo  ║   Teams Verifica Downloader - Installazione         ║
echo  ║   Esegui questo file UNA SOLA VOLTA                  ║
echo  ╚══════════════════════════════════════════════════════╝
echo.

REM ── Verifica Python ──────────────────────────────────────────────────────────
python --version >nul 2>&1
if errorlevel 1 (
    echo  [ERRORE] Python non trovato!
    echo.
    echo  Installa Python da: https://www.python.org/downloads/
    echo  Durante l'installazione spunta "Add Python to PATH"
    echo.
    pause
    exit /b 1
)

echo  [OK] Python trovato.
echo.

REM ── pip upgrade ───────────────────────────────────────────────────────────────
echo  [1/3] Aggiornamento pip...
python -m pip install --upgrade pip --quiet

REM ── Playwright ───────────────────────────────────────────────────────────────
echo  [2/3] Installazione Playwright...
python -m pip install playwright --quiet
if errorlevel 1 (
    echo  [ERRORE] Impossibile installare Playwright.
    pause
    exit /b 1
)
echo  [OK] Playwright installato.
echo.

REM ── Browser Chromium ─────────────────────────────────────────────────────────
echo  [3/3] Download browser Chromium (necessario la prima volta, ~170 MB)...
python -m playwright install chromium
if errorlevel 1 (
    echo  [ERRORE] Impossibile scaricare Chromium.
    pause
    exit /b 1
)
echo  [OK] Chromium pronto.
echo.

echo  ╔══════════════════════════════════════════════════════╗
echo  ║   Setup completato!                                  ║
echo  ║   Ora puoi usare  2_AVVIA.bat  per scaricare         ║
echo  ║   gli elaborati degli studenti.                      ║
echo  ╚══════════════════════════════════════════════════════╝
echo.
pause
