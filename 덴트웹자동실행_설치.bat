@echo off
rem Self-elevate, then run DentWebAutostart.ps1 -RemoveStartupShortcut
net session >nul 2>&1
if %errorlevel% neq 0 (
  powershell -NoProfile -Command "Start-Process -FilePath '%~f0' -Verb RunAs"
  exit /b
)
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0DentWebAutostart.ps1" -RemoveStartupShortcut %*
echo.
pause
