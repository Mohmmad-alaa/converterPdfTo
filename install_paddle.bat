@echo off
chcp 65001 >nul
title Muhawwil - Install PaddleOCR
cd /d "%~dp0"

if not exist "%~dp0paddle_runtime\python.exe" (
  if exist "%~dp0Muhawwil-PaddleOCR-Pack.zip" (
    echo Extracting PaddleOCR pack... this may take 1-3 minutes.
    if exist "%SystemRoot%\System32\tar.exe" (
      "%SystemRoot%\System32\tar.exe" -xf "%~dp0Muhawwil-PaddleOCR-Pack.zip" -C "%~dp0"
    ) else (
      powershell.exe -NoProfile -ExecutionPolicy Bypass -Command "Expand-Archive -LiteralPath '%~dp0Muhawwil-PaddleOCR-Pack.zip' -DestinationPath '%~dp0' -Force"
    )
  ) else (
    echo [ERROR] PaddleOCR pack was not found.
    echo Extract Muhawwil-PaddleOCR-Pack.zip inside the Muhawwil app folder,
    echo then run install_paddle.bat again.
    if /i not "%~1"=="--check" pause
    exit /b 1
  )
)

if not exist "%~dp0paddle_runtime\python.exe" (
  echo [ERROR] paddle_runtime\python.exe is still missing.
  if /i not "%~1"=="--check" pause
  exit /b 1
)

echo Testing PaddleOCR...
"%~dp0paddle_runtime\python.exe" -c "import paddle, paddleocr; print('PaddleOCR OK')"
if errorlevel 1 (
  echo [FAILED] PaddleOCR could not start.
) else (
  echo [OK] PaddleOCR is ready. Restart the app with run.bat.
)

echo.
if /i not "%~1"=="--check" pause
