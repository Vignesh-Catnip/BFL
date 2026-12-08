@echo off
rem KTFL Repeat PO robot.  Usage:  run_repeat_po.bat [path\to\buyer_input.xlsx]
rem Mode (CHECK / CREATE) is set in .env  ->  PO_MODE
cd /d "%~dp0"
if not exist .env (
    echo .env not found - copy .env.example to .env and fill it in.
    pause
    exit /b 1
)
rem "python -m robot" works even when the Python Scripts folder is not on PATH
set PY=python
where python >nul 2>nul || set PY=py
if "%~1"=="" (
    %PY% -m robot --outputdir output tasks\repeat_po.robot
) else (
    %PY% -m robot --outputdir output --variable INPUT_FILE:%1 tasks\repeat_po.robot
)
set RC=%ERRORLEVEL%
echo.
echo Finished (exit code %RC%). Log: output\log.html
pause
exit /b %RC%
