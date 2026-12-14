@echo off
chcp 65001 >nul
title Muhawwil - PDF & Images to Office
cd /d "%~dp0"
echo ============================================
echo   Muhawwil
echo ============================================

set "PY_EXE=%~dp0runtime\python.exe"
if not exist "%PY_EXE%" set "PY_EXE=%~dp0.venv\Scripts\python.exe"
if not exist "%PY_EXE%" set "PY_EXE=python"

"%PY_EXE%" "%~dp0launcher.py"
pause
