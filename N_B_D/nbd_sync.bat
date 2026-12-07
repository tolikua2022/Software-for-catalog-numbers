@echo off
rem Started by the "Obnovit bazu Access" button in the HTML program (link nbd-sync:all or nbd-sync:refresh).
rem 1) transfers your records into Free_Db.accdb, 2) refreshes the data inside the HTML program from the database.
cd /d "%~dp0"
echo %~1 | find /i "refresh" >nul && goto refresh
powershell -NoProfile -ExecutionPolicy Bypass -Command "& ([ScriptBlock]::Create([IO.File]::ReadAllText('%~dp0nbd_import.ps1', [Text.Encoding]::UTF8))) -Root '%~dp0' -Auto -Link '%~1'"
if errorlevel 1 exit /b 1
:refresh
powershell -NoProfile -ExecutionPolicy Bypass -Command "& ([ScriptBlock]::Create([IO.File]::ReadAllText('%~dp0nbd_refresh.ps1', [Text.Encoding]::UTF8))) -Root '%~dp0' -Auto"
