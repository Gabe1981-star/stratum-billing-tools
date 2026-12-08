@echo off
title Stratum Billings Recon Tool - Stratum Benefits
color 1F
echo.
echo ============================================================
echo   Stratum Billings Recon Tool
echo   Stratum Benefits (Pty) Ltd
echo ============================================================
echo.

REM ── Check Python is installed ─────────────────────────────────────────────
python --version >nul 2>&1
if %errorlevel% neq 0 (
    echo [ERROR] Python is not installed or not in PATH.
    echo.
    echo Please install Python 3.10 or later from https://www.python.org/downloads/
    echo Make sure to tick "Add Python to PATH" during installation.
    echo.
    pause
    exit /b 1
)

echo [OK] Python found:
python --version
echo.

REM ── Check pip ─────────────────────────────────────────────────────────────
pip --version >nul 2>&1
if %errorlevel% neq 0 (
    echo [ERROR] pip is not available. Please reinstall Python with pip included.
    pause
    exit /b 1
)

REM ── Install / update requirements ─────────────────────────────────────────
echo [INFO] Checking and installing required packages...
echo        (This may take a minute on first run)
echo.

pip install -r "%~dp0requirements.txt" --quiet --upgrade
if %errorlevel% neq 0 (
    echo.
    echo [ERROR] Failed to install required packages.
    echo         Please check your internet connection and try again.
    echo         If behind a corporate proxy, contact your IT department.
    echo.
    pause
    exit /b 1
)

echo [OK] All packages installed.
echo.

REM ── Launch Streamlit ──────────────────────────────────────────────────────
echo [INFO] Launching Stratum Billings Recon Tool in your browser...
echo        (A browser window will open automatically)
echo        (Keep this window open while using the tool)
echo.
echo        To stop the tool, close this window or press Ctrl+C
echo.

cd /d "%~dp0"
python -m streamlit run recon_app.py --server.headless false --browser.gatherUsageStats false

if %errorlevel% neq 0 (
    echo.
    echo [ERROR] The Streamlit app encountered an error.
    echo         Please check the error message above.
    echo.
    pause
)
