@echo off
chcp 65001 >nul
title Muhawwil - Make Searchable PDF
cd /d "%~dp0"

if "%~1"=="" (
  echo Drag a PDF file onto this BAT file, or run:
  echo   make_searchable.bat "C:\path\file.pdf"
  echo.
  pause
  exit /b 1
)

set "PY_EXE=%~dp0runtime\python.exe"
if not exist "%PY_EXE%" set "PY_EXE=python"

set "OUT=%~dpn1_searchable.pdf"
"%PY_EXE%" "%~dp0make_searchable_pdf.py" "%~1" "%OUT%" --engine paddle --dpi 150
if errorlevel 1 (
  echo.
  echo [FAILED] Could not create searchable PDF.
) else (
  echo.
  echo [OK] Created: "%OUT%"
)
echo.
if /i not "%~2"=="--check" pause
