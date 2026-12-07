@echo off
rem One-time setup: lets the "Obnovit bazu Access" button in the HTML program start nbd_sync.bat from this folder.
rem Writes only to HKEY_CURRENT_USER (no administrator rights needed). Run again if you move the N_B_D folder.
reg add "HKCU\Software\Classes\nbd-sync" /ve /d "URL:NBD sync" /f >nul
reg add "HKCU\Software\Classes\nbd-sync" /v "URL Protocol" /d "" /f >nul
reg add "HKCU\Software\Classes\nbd-sync\shell\open\command" /ve /d "cmd.exe /c call \"%~dp0nbd_sync.bat\" \"%%1\"" /f >nul
if errorlevel 1 (echo ERROR: could not register the button. & pause & exit /b 1)
echo OK. The button "Obnovit bazu Access" is ready: %~dp0nbd_sync.bat
pause