@echo off
rem Adds the Refdesk button to Word for this Windows user. No admin rights needed.
set "DIR=%APPDATA%\Refdesk"
if not exist "%DIR%" mkdir "%DIR%"
curl.exe -fsSL "https://trabiin.github.io/refdesk/manifest.xml" -o "%DIR%\manifest.xml" || (echo Could not download Refdesk. Check your internet connection. & pause & exit /b 1)
reg add "HKCU\Software\Microsoft\Office\16.0\WEF\Developer" /v "6f0b0a52-7c1e-4d0e-9a57-3b7d1c5e8a21" /t REG_SZ /d "%DIR%\manifest.xml" /f >nul || (echo Could not register Refdesk with Word. & pause & exit /b 1)
echo Refdesk is installed. Close Word completely, then open it again.
echo If there is no Refdesk button on the Home tab: Home, Add-ins, More Add-ins, Developer Add-ins, Refdesk.
pause
