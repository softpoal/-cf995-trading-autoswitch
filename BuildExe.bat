@echo off
setlocal
cd /d "%~dp0"
set CSC=
if exist "%WINDIR%\Microsoft.NET\Framework64\v4.0.30319\csc.exe" set CSC=%WINDIR%\Microsoft.NET\Framework64\v4.0.30319\csc.exe
if not defined CSC if exist "%WINDIR%\Microsoft.NET\Framework\v4.0.30319\csc.exe" set CSC=%WINDIR%\Microsoft.NET\Framework\v4.0.30319\csc.exe
if not defined CSC if exist "%WINDIR%\Microsoft.NET\Framework64\v3.5\csc.exe" set CSC=%WINDIR%\Microsoft.NET\Framework64\v3.5\csc.exe
if not defined CSC if exist "%WINDIR%\Microsoft.NET\Framework\v3.5\csc.exe" set CSC=%WINDIR%\Microsoft.NET\Framework\v3.5\csc.exe
if not defined CSC (
  echo Cannot find csc.exe. Please install .NET Framework 4.
  pause
  exit /b 1
)
"%CSC%" /nologo /target:winexe /platform:anycpu /win32icon:app.ico /win32manifest:app.manifest /out:TradingAutoSwitch.exe Launcher.cs
if errorlevel 1 (
  echo Build failed.
  pause
  exit /b 1
)
echo Done: TradingAutoSwitch.exe
pause
