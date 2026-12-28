@echo off
chcp 65001 >nul
title CF995 Trading AutoSwitch - Setup
setlocal
cd /d "%~dp0"
set CSC=
if exist "%WINDIR%\Microsoft.NET\Framework64\v4.0.30319\csc.exe" set CSC=%WINDIR%\Microsoft.NET\Framework64\v4.0.30319\csc.exe
if not defined CSC if exist "%WINDIR%\Microsoft.NET\Framework\v4.0.30319\csc.exe" set CSC=%WINDIR%\Microsoft.NET\Framework\v4.0.30319\csc.exe
if not defined CSC if exist "%WINDIR%\Microsoft.NET\Framework64\v3.5\csc.exe" set CSC=%WINDIR%\Microsoft.NET\Framework64\v3.5\csc.exe
if not defined CSC if exist "%WINDIR%\Microsoft.NET\Framework\v3.5\csc.exe" set CSC=%WINDIR%\Microsoft.NET\Framework\v3.5\csc.exe
if not defined CSC goto fail
"%CSC%" /nologo /target:winexe /platform:anycpu /win32icon:app_monitor.ico /win32manifest:app.manifest /out:TradingAutoSwitch.exe Launcher.cs
if errorlevel 1 goto fail
powershell -STA -ExecutionPolicy Bypass -WindowStyle Hidden -Command "$ws=New-Object -ComObject WScript.Shell; $lnk=Join-Path ([Environment]::GetFolderPath('Desktop')) 'C哥交易程式自動開關.lnk'; if (Test-Path -LiteralPath $lnk) { Remove-Item -LiteralPath $lnk -Force }; $sc=$ws.CreateShortcut($lnk); $sc.TargetPath=(Join-Path (Get-Location) 'TradingAutoSwitch.exe'); $sc.WorkingDirectory=(Get-Location).Path; $sc.IconLocation=((Join-Path (Get-Location) 'TradingAutoSwitch.exe')+',0'); $sc.Description='C哥的程式交易 - 交易程式自動開關'; $sc.Save(); Add-Type -AssemblyName System.Windows.Forms; [System.Windows.Forms.MessageBox]::Show('安裝完成，桌面已建立捷徑，程式將自動開啟。','C哥交易程式自動開關') | Out-Null"
start "" "%~dp0TradingAutoSwitch.exe"
exit /b 0
:fail
echo Setup failed. Please install .NET Framework 4 and try again.
pause
exit /b 1
