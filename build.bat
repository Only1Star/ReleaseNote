@echo off
cd /d "%~dp0"
dotnet build -c Release
if errorlevel 1 (
  echo.
  echo Build failed.
  exit /b 1
)
echo.
echo Build OK: bin\Release\net8.0-windows\ReleaseNoteTool.exe
pause