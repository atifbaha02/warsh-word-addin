@echo off
title Warsh Word Add-in - Install
set "SRC=%~dp0manifest.xml"
set "DEST=%APPDATA%\WarshWordAddin"

echo.
echo  Warsh Word Add-in
echo  -----------------

if not exist "%SRC%" (
  echo  [!] manifest.xml was not found next to this file.
  echo      Keep install-windows.bat and manifest.xml in the same folder.
  echo.
  pause
  exit /b 1
)

findstr /c:"YOUR-USERNAME" "%SRC%" >nul
if %errorlevel%==0 (
  echo  [!] manifest.xml still contains YOUR-USERNAME.
  echo      Replace it with the GitHub username first.
  echo.
  pause
  exit /b 1
)

if not exist "%DEST%" mkdir "%DEST%"
copy /y "%SRC%" "%DEST%\manifest.xml" >nul
reg add "HKCU\Software\Microsoft\Office\16.0\WEF\Developer" /v "WarshWordAddin" /t REG_SZ /d "%DEST%\manifest.xml" /f >nul
if not %errorlevel%==0 (
  echo  [!] Could not register the add-in. Your organisation may block add-ins.
  echo.
  pause
  exit /b 1
)
echo  [OK] Add-in installed.

rem optional: install fonts placed in the 'font' folder (per user, no admin needed)
set "FONTDIR=%LOCALAPPDATA%\Microsoft\Windows\Fonts"
set "HAVEFONT="
for %%F in ("%~dp0font\*.ttf" "%~dp0font\*.otf") do (
  if not exist "%FONTDIR%" mkdir "%FONTDIR%"
  copy /y "%%~fF" "%FONTDIR%\%%~nxF" >nul
  reg add "HKCU\Software\Microsoft\Windows NT\CurrentVersion\Fonts" /v "%%~nF (TrueType)" /t REG_SZ /d "%FONTDIR%\%%~nxF" /f >nul
  set "HAVEFONT=1"
)
if defined HAVEFONT echo  [OK] Font installed.

echo.
echo  Close Word completely, open it again,
echo  then click the Warsh button on the Home tab.
echo.
pause
