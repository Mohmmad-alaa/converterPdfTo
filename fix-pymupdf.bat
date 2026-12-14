@echo off
chcp 65001 >nul
title Muhawwil - PyMuPDF Fix
cd /d "%~dp0"

if not exist "%~dp0runtime\python.exe" (
  echo [ERROR] Put this file inside the Muhawwil app folder.
  echo Current folder: %CD%
  pause
  exit /b 1
)

if not exist "%~dp0runtime\Lib\site-packages\pymupdf" (
  echo [ERROR] pymupdf folder was not found.
  pause
  exit /b 1
)

echo Copying Microsoft Visual C++ runtime DLLs...
copy /Y "%~dp0msvcp140.dll" "%~dp0runtime\" >nul
copy /Y "%~dp0msvcp140_1.dll" "%~dp0runtime\" >nul
copy /Y "%~dp0msvcp140_2.dll" "%~dp0runtime\" >nul
copy /Y "%~dp0msvcp140_atomic_wait.dll" "%~dp0runtime\" >nul
copy /Y "%~dp0msvcp140_codecvt_ids.dll" "%~dp0runtime\" >nul
copy /Y "%~dp0concrt140.dll" "%~dp0runtime\" >nul
copy /Y "%~dp0vcruntime140.dll" "%~dp0runtime\" >nul
copy /Y "%~dp0vcruntime140_1.dll" "%~dp0runtime\" >nul

copy /Y "%~dp0msvcp140.dll" "%~dp0runtime\Lib\site-packages\pymupdf\" >nul
copy /Y "%~dp0msvcp140_1.dll" "%~dp0runtime\Lib\site-packages\pymupdf\" >nul
copy /Y "%~dp0msvcp140_2.dll" "%~dp0runtime\Lib\site-packages\pymupdf\" >nul

echo Testing PyMuPDF...
"%~dp0runtime\python.exe" -c "import pymupdf; print('PyMuPDF OK:', pymupdf.__version__)"
if errorlevel 1 (
  echo.
  echo [FAILED] PyMuPDF still cannot load. Send diagnostic.txt to support.
) else (
  echo.
  echo [OK] PyMuPDF is working. Restart the app with run.bat.
)

echo.
if /i not "%~1"=="--check" pause
