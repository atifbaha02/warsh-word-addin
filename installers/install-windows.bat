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

rem font: install AALMAGHRIBI only if it is not already on this PC
set "FONTOK="
reg query "HKCU\Software\Microsoft\Windows NT\CurrentVersion\Fonts" 2>nul | findstr /i "AALMAGHRIBI" >nul && set "FONTOK=1"
reg query "HKLM\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts" 2>nul | findstr /i "AALMAGHRIBI" >nul && set "FONTOK=1"
if exist "%WINDIR%\Fonts\*AALMAGHRIBI*" set "FONTOK=1"
if exist "%LOCALAPPDATA%\Microsoft\Windows\Fonts\*AALMAGHRIBI*" set "FONTOK=1"
if defined FONTOK goto fontskip

set "FONTDIR=%LOCALAPPDATA%\Microsoft\Windows\Fonts"
set "HAVEFONT="
if not exist "%FONTDIR%" mkdir "%FONTDIR%"
for %%F in ("%~dp0font\*.otf") do (
  copy /y "%%~fF" "%FONTDIR%\%%~nxF" >nul
  reg add "HKCU\Software\Microsoft\Windows NT\CurrentVersion\Fonts" /v "%%~nF (OpenType)" /t REG_SZ /d "%FONTDIR%\%%~nxF" /f >nul
  set "HAVEFONT=1"
)
for %%F in ("%~dp0font\*.ttf") do (
  copy /y "%%~fF" "%FONTDIR%\%%~nxF" >nul
  reg add "HKCU\Software\Microsoft\Windows NT\CurrentVersion\Fonts" /v "%%~nF (TrueType)" /t REG_SZ /d "%FONTDIR%\%%~nxF" /f >nul
  set "HAVEFONT=1"
)
if defined HAVEFONT echo  [OK] Font AALMAGHRIBI installed.
if not defined HAVEFONT echo  [!] Font not found in the 'font' folder. Please install AALMAGHRIBI manually.
goto fontdone

:fontskip
echo  [OK] Font AALMAGHRIBI is already installed - skipped.

:fontdone

echo.
echo  Close Word completely, open it again,
echo  then click the Warsh button on the Home tab.
echo.
pause
