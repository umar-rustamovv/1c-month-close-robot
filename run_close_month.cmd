@echo off
REM Month-close run for Task Scheduler (tools\setup_schedule.ps1) or by hand.
REM Must run IN THE INTERACTIVE USER SESSION, not as a service: a service
REM lives in session 0 with no desktop and the 1C thin client cannot open
REM its window there.
REM ASCII only on purpose: cmd.exe reads .cmd files in the OEM codepage.
REM Extra arguments are passed through, e.g.:  run_close_month.cmd --dry-run

cd /d "%~dp0"
set PYTHONIOENCODING=utf-8
set VIRTUAL_INPUT_ALLOW_REAL=0
if not exist logs mkdir logs

REM Timestamp via PowerShell: wmic is removed on fresh Windows 11 builds.
for /f %%I in ('powershell -NoProfile -Command "Get-Date -Format yyyyMMdd_HHmm"') do set DT=%%I
set LOG=logs\close_%DT%.log

echo [%date% %time%] start close_month.py %* >> "%LOG%"
python -u "%~dp0close_month.py" %* >> "%LOG%" 2>&1
set CODE=%ERRORLEVEL%
echo [%date% %time%] exit code %CODE% >> "%LOG%"
exit /b %CODE%
