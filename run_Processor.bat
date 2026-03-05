@echo off
title Batch Invoice Processor
color 1F
cls

echo ============================================================
echo   BATCH INVOICE PROCESSOR
echo ============================================================
echo.
echo   Starting... please wait.
echo.

REM ── Check Python is installed ────────────────────────────────
python --version >nul 2>&1
if errorlevel 1 (
    color 4F
    echo ============================================================
    echo   ERROR: Python is not installed on this computer.
    echo ============================================================
    echo.
    echo   Please contact your IT support or consultant.
    echo.
    pause
    exit /b 1
)

REM ── Check config.xlsx exists ─────────────────────────────────
if not exist "%~dp0config.xlsx" (
    color 4F
    echo ============================================================
    echo   ERROR: config.xlsx not found!
    echo ============================================================
    echo.
    echo   Please make sure config.xlsx is in the same folder
    echo   as this file, then try again.
    echo.
    pause
    exit /b 1
)

REM ── Check script exists ──────────────────────────────────────
if not exist "%~dp0batch_invoice_processor.py" (
    color 4F
    echo ============================================================
    echo   ERROR: batch_invoice_processor.py not found!
    echo ============================================================
    echo.
    echo   Please contact your IT support or consultant.
    echo.
    pause
    exit /b 1
)

REM ── Run the processor ────────────────────────────────────────
echo   Reading settings from config.xlsx...
echo.
python "%~dp0batch_invoice_processor.py"

REM ── Check result ─────────────────────────────────────────────
if errorlevel 1 (
    color 4F
    echo.
    echo ============================================================
    echo   Something went wrong. Please check the messages above.
    echo   Contact your IT support or consultant if needed.
    echo ============================================================
) else (
    color 2F
    echo.
    echo ============================================================
    echo   All done! Check your Output Folder for the results.
    echo ============================================================
)

echo.
echo   Press any key to close this window...
pause >nul