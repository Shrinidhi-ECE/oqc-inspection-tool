@echo off
title OQC Tool - EXE Builder
color 0B
echo.
echo ============================================
echo   OQC TOOL  -  EXE Build Script
echo   Developed by: Shrinidhi S
echo ============================================
echo.

REM Check Python
python --version >nul 2>&1
if errorlevel 1 (
    echo [ERROR] Python not found. Please install Python 3.9+ from python.org
    pause
    exit /b 1
)
echo [OK] Python found.

REM Install dependencies
echo.
echo [STEP 1] Installing required packages...
pip install pyinstaller openpyxl pillow --quiet
if errorlevel 1 (
    echo [ERROR] Failed to install packages. Check internet connection.
    pause
    exit /b 1
)
echo [OK] Packages installed.

REM Build EXE
echo.
echo [STEP 2] Building EXE (this may take 1-3 minutes)...
pyinstaller oqc_tool.spec --clean --noconfirm

if errorlevel 1 (
    echo.
    echo [ERROR] Build failed. See above for details.
    pause
    exit /b 1
)

echo.
echo ============================================
echo   BUILD SUCCESSFUL!
echo.
echo   Your EXE is at:
echo   dist\OQC_Tool.exe
echo.
echo   Copy the entire 'dist\OQC_Tool' folder
echo   (or single EXE) to any Windows PC.
echo   No Python installation required!
echo ============================================
echo.
pause
