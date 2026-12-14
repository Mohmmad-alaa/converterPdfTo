@echo off
chcp 65001 >nul
cd /d "%~dp0"
title Creating Muhawwil Portable ZIP

set "PY_EXE=%~dp0runtime\python.exe"
if not exist "%PY_EXE%" set "PY_EXE=python"

"%PY_EXE%" "%~dp0build_production.py"
pause
