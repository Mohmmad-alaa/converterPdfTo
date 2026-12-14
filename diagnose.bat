@echo off
chcp 65001 >nul
title Muhawwil Diagnose
cd /d "%~dp0"

if not exist "%~dp0runtime\python.exe" (
  echo [ERROR] runtime\python.exe was not found.
  echo Put this file inside the Muhawwil app folder.
  echo.
  echo Current folder: %CD%
  if /i not "%~1"=="--check" pause
  exit /b 1
)

set "PYTHONNOUSERSITE=1"
"%~dp0runtime\python.exe" "%~dp0diagnose.py"
echo.
echo Send diagnostic.txt to support.
if /i not "%~1"=="--check" pause
