@echo off
title Teams Verifica Downloader

REM ── Avvia l'applicazione ─────────────────────────────────────────────────────
python --version >nul 2>&1
if errorlevel 1 (
    echo  [ERRORE] Python non trovato. Esegui prima "1_SETUP_prima_volta.bat"
    pause
    exit /b 1
)

REM Cambia directory nella cartella dove si trova questo .bat
cd /d "%~dp0"

python teams_downloader.py
if errorlevel 1 (
    echo.
    echo  [ERRORE] Il programma si e' chiuso con un errore.
    echo  Assicurati di aver eseguito prima "1_SETUP_prima_volta.bat"
    pause
)
