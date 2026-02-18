@echo off
REM ============================================================================
REM build_exe.bat — Build FormatGBG Windows executable
REM ============================================================================
REM
REM This script builds the FormatGBG application into a standalone .exe file.
REM
REM Prerequisites:
REM   - Python 3.8+ installed and on PATH
REM   - pip available
REM
REM Usage:
REM   Simply double-click this file or run from command prompt:
REM     build_exe.bat
REM
REM ============================================================================

echo.
echo ============================================
echo   FormatGBG - Building Windows Executable
echo ============================================
echo.

REM Check Python installation
python --version >nul 2>&1
if errorlevel 1 (
    echo ERROR: Python is not installed or not on PATH.
    echo Please install Python 3.8+ from https://python.org
    pause
    exit /b 1
)

REM Install dependencies
echo [1/3] Installing dependencies...
pip install python-pptx python-docx Pillow pyinstaller
if errorlevel 1 (
    echo ERROR: Failed to install dependencies.
    pause
    exit /b 1
)

echo.
echo [2/3] Building executable...

REM Build with PyInstaller
REM --onefile: Single .exe file
REM --windowed: No console window (GUI app)
REM --name: Output filename
REM --add-data: Include logo if present
if exist goteborg_logo.png (
    pyinstaller --onefile --windowed --name "FormatGBG" --add-data "goteborg_logo.png;." format_gbg.py
) else (
    pyinstaller --onefile --windowed --name "FormatGBG" format_gbg.py
)

if errorlevel 1 (
    echo ERROR: Build failed.
    pause
    exit /b 1
)

echo.
echo [3/3] Build complete!
echo.
echo ============================================
echo   Executable created: dist\FormatGBG.exe
echo ============================================
echo.
echo You can now:
echo   1. Copy dist\FormatGBG.exe anywhere on your computer
echo   2. Double-click it to launch the GUI
echo   3. Or run from command line: FormatGBG.exe input.pptx
echo.
echo Optional: Place goteborg_logo.png next to FormatGBG.exe
echo           for the Goteborgs Stad logo to appear in documents.
echo.
pause
