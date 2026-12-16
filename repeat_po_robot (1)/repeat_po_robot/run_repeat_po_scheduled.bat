@echo off
rem KTFL Repeat PO robot - unattended start for Windows Task Scheduler (no pause, no prompts).
rem Needs: the PC is on, the user is logged in and the screen is NOT locked (SAP GUI scripting works on the desktop).
rem The console text of the last run is saved in scheduler_last_run.txt (this folder, overwritten every run).
cd /d "%~dp0"
set LOG=%~dp0scheduler_last_run.txt
echo Started %date% %time% > "%LOG%"
echo Folder: %CD% >> "%LOG%"
if not exist .env (
    echo .env not found in %CD% >> "%LOG%"
    exit /b 1
)

rem do not start a second run while the previous one is still going (a lock older than 6 hours is stale)
set LOCK=%TEMP%\repeat_po_robot.lock
if exist "%LOCK%" powershell -NoProfile -Command "if ((Get-Item '%LOCK%').LastWriteTime -lt (Get-Date).AddHours(-6)) { Remove-Item '%LOCK%' }" >nul 2>nul
if exist "%LOCK%" (
    echo Previous run still going / lock file %LOCK% exists - skipped >> "%LOG%"
    exit /b 2
)
echo %date% %time% > "%LOCK%"

set PY=python
where python >nul 2>nul || set PY=py
echo Python launcher: %PY% >> "%LOG%"
%PY% -m robot --output NONE --log NONE --report NONE tasks\repeat_po.robot >> "%LOG%" 2>&1
set RC=%ERRORLEVEL%
echo Finished %date% %time% exit code %RC% >> "%LOG%"

del "%LOCK%" >nul 2>nul
exit /b %RC%
