@echo off
title Warsh Word Add-in - Uninstall
reg delete "HKCU\Software\Microsoft\Office\16.0\WEF\Developer" /v "WarshWordAddin" /f >nul 2>&1
if exist "%APPDATA%\WarshWordAddin" rmdir /s /q "%APPDATA%\WarshWordAddin"
echo.
echo  Removed. Restart Word.
echo  (The AALMAGHRIBI fonts were left installed.)
echo.
pause
