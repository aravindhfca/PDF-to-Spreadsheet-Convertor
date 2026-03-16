@echo off
title PDF to Excel Converter - Setup & Launch
color 0A

echo.
echo  ============================================
echo   PDF to Excel Converter - Windows Launcher
echo  ============================================
echo.

:: ── Check if Python is installed ─────────────────────────────
python --version >nul 2>&1
IF ERRORLEVEL 1 (
    echo  [ERROR] Python is not installed or not in PATH.
    echo.
    echo  Please install Python from https://www.python.org/downloads/
    echo  IMPORTANT: During installation, check the box that says
    echo             "Add Python to PATH" before clicking Install.
    echo.
    pause
    start https://www.python.org/downloads/
    exit /b 1
)

echo  [OK] Python found.
python --version
echo.

:: ── Check if pip is available ─────────────────────────────────
pip --version >nul 2>&1
IF ERRORLEVEL 1 (
    echo  [ERROR] pip is not available. Trying to install it...
    python -m ensurepip --upgrade
)

:: ── Check if Java is installed (required by tabula-py) ────────
java -version >nul 2>&1
IF ERRORLEVEL 1 (
    echo  [WARNING] Java was not found. tabula-py requires Java to work.
    echo.
    echo  Please install Java from https://www.java.com/en/download/
    echo  After installing Java, re-run this script.
    echo.
    pause
    start https://www.java.com/en/download/
    exit /b 1
)

echo  [OK] Java found.
java -version 2>&1 | findstr /i "version"
echo.

:: ── Upgrade pip silently ──────────────────────────────────────
echo  Upgrading pip...
python -m pip install --upgrade pip --quiet
echo  [OK] pip is up to date.
echo.

:: ── Install required Python packages ─────────────────────────
echo  Installing required packages (this may take a minute)...
echo.

pip install pandas --quiet
IF ERRORLEVEL 1 ( echo  [ERROR] Failed to install pandas. & pause & exit /b 1 )
echo  [OK] pandas installed.

pip install tabula-py --quiet
IF ERRORLEVEL 1 ( echo  [ERROR] Failed to install tabula-py. & pause & exit /b 1 )
echo  [OK] tabula-py installed.

pip install openpyxl --quiet
IF ERRORLEVEL 1 ( echo  [ERROR] Failed to install openpyxl. & pause & exit /b 1 )
echo  [OK] openpyxl installed.

pip install xlrd --quiet
IF ERRORLEVEL 1 ( echo  [ERROR] Failed to install xlrd. & pause & exit /b 1 )
echo  [OK] xlrd installed.

echo.
echo  ============================================
echo   All prerequisites installed successfully!
echo  ============================================
echo.

:: ── Launch the app ────────────────────────────────────────────
echo  Launching PDF to Excel Converter...
echo.

:: Look for the script in the same folder as this .bat file
SET SCRIPT_DIR=%~dp0
SET SCRIPT_PATH=%SCRIPT_DIR%pdf_to_excel_converter.py

IF NOT EXIST "%SCRIPT_PATH%" (
    echo  [ERROR] Could not find pdf_to_excel_converter.py
    echo  Make sure it is in the same folder as this launcher:
    echo  %SCRIPT_DIR%
    echo.
    pause
    exit /b 1
)

python "%SCRIPT_PATH%"

:: ── If app closes with an error, keep the window open ─────────
IF ERRORLEVEL 1 (
    echo.
    echo  [ERROR] The app exited with an error. See message above.
    pause
)
