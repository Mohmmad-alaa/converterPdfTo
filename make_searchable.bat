@echo off
chcp 65001 >nul
title Muhawwil - Make Searchable PDF
cd /d "%~dp0"

if "%~1"=="" (
  echo.
  echo  Muhawwil - Add search to PDF
  echo  ============================
  echo  Drag the PDF file into this window, then press Enter.
  echo  Or paste its full path and press Enter.
  echo.
  set /p "PDF_PATH=> "
) else (
  set "PDF_PATH=%~1"
)

set "PDF_PATH=%PDF_PATH:"=%"
if not defined PDF_PATH (
  echo No file was entered.
  if /i not "%~2"=="--check" pause
  exit /b 1
)

if not exist "%PDF_PATH%" (
  echo [ERROR] File not found: "%PDF_PATH%"
  if /i not "%~2"=="--check" pause
  exit /b 1
)

for %%F in ("%PDF_PATH%") do set "OUT=%%~dpnF_searchable.pdf"

set "PY_EXE=%~dp0runtime\python.exe"
if not exist "%PY_EXE%" set "PY_EXE=python"

echo.
echo Processing: "%PDF_PATH%"
echo Please wait...
"%PY_EXE%" "%~dp0make_searchable_pdf.py" "%PDF_PATH%" "%OUT%" --engine paddle --dpi 150
if errorlevel 1 (
  echo.
  echo [FAILED] Could not create searchable PDF.
) else (
  echo.
  echo [OK] Created: "%OUT%"
  echo Open it and press Ctrl+F to search.
)
echo.
if /i not "%~2"=="--check" pause
