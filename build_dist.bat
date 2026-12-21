@echo off
cd /d "%~dp0"
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0build_dist.ps1" %*
if errorlevel 1 (
  echo.
  echo Build dist failed.
  exit /b 1
)
echo.
pause