@echo off
chcp 65001 >nul
title Muhawwil Doctor
cd /d "%~dp0"
echo ============================================
echo   Muhawwil - Library Check
echo ============================================
echo.

if not exist "%~dp0ocr_engine.py" (
  echo [ERROR] Put doctor.bat inside the Muhawwil app folder,
  echo         next to run.bat and ocr_engine.py.
  echo.
  echo Current folder: %CD%
  echo.
  if /i not "%~1"=="--check" pause
  exit /b 1
)

set "PY_EXE=%~dp0runtime\python.exe"
if not exist "%PY_EXE%" set "PY_EXE=%~dp0.venv\Scripts\python.exe"
if not exist "%PY_EXE%" set "PY_EXE=python"

"%PY_EXE%" -c "import PIL, fastapi, uvicorn, docx, openpyxl, pptx, pdfplumber, pymupdf, pdf2docx, cv2, numpy; import winrt.windows.media.ocr, winrt.windows.globalization, winrt.windows.graphics.imaging, winrt.windows.security.cryptography; print('ALL IMPORTS OK')"
if errorlevel 1 (
  echo.
  echo [FAILED] A library is missing. See the error above.
) else (
  echo.
  "%PY_EXE%" -c "import ocr_engine; print('OCR available:', ocr_engine.available()); print('Languages:', ocr_engine.languages())"
)

echo.
if exist "%~dp0paddle_runtime\python.exe" (
  "%~dp0paddle_runtime\python.exe" -c "import paddle, paddleocr; print('PaddleOCR OK')" 2>nul
) else (
  echo PaddleOCR optional pack: not installed
)

echo.
if /i not "%~1"=="--check" pause
