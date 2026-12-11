@echo off
rem KTFL Repeat PO robot - unattended start for Windows Task Scheduler (no pause, no prompts).
rem Needs: the PC is on, the user is logged in and the screen is NOT locked (SAP GUI scripting works on the desktop).
cd /d "%~dp0"
if not exist .env exit /b 1

rem do not start a second run while the previous one is still going
set LOCK=%TEMP%\repeat_po_robot.lock
if exist "%LOCK%" (
    rem a lock older than 6 hours is stale (PC restarted / run killed) - remove it
    forfiles /p "%TEMP%" /m repeat_po_robot.lock /h 6 >nul 2>nul && del "%LOCK%" >nul 2>nul
)
if exist "%LOCK%" exit /b 2
echo %date% %time% > "%LOCK%"

set PY=python
where python >nul 2>nul || set PY=py
%PY% -m robot --output NONE --log NONE --report NONE tasks\repeat_po.robot >nul 2>&1
set RC=%ERRORLEVEL%

del "%LOCK%" >nul 2>nul
exit /b %RC%
