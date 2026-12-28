@echo off
net session >nul 2>&1
if %errorlevel% neq 0 (
  powershell -NoProfile -ExecutionPolicy Bypass -Command "Start-Process '%~f0' -Verb RunAs"
  exit /b
)
powershell -STA -NoProfile -ExecutionPolicy Bypass -File "%~dp0TradingAutoSwitch.ps1" -Mode GUI
