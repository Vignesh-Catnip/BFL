@echo off
rem KTFL Repeat PO robot.  Usage:  run_repeat_po.bat [path\to\buyer_input.xlsx]
rem Mode (CHECK / CREATE) is set in .env  ->  PO_MODE
cd /d "%~dp0"
if not exist .env (
    echo .env not found - copy .env.example to .env and fill it in.
    exit /b 1
)
if "%~1"=="" (
    robot --outputdir output tasks\repeat_po.robot
) else (
    robot --outputdir output --variable INPUT_FILE:%1 tasks\repeat_po.robot
)
exit /b %ERRORLEVEL%
