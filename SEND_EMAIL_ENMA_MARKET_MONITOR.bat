@echo off
setlocal enabledelayedexpansion

:: Current user's home directory (adapts automatically to whoever runs the script)
set "USER_HOME=%USERPROFILE%"
set "ENV_NAME=EPSI"

:: List of candidate Python locations to try, in order of preference
set "CANDIDATE_1=%USER_HOME%\AppData\Local\miniconda3\envs\%ENV_NAME%\python.exe"
set "CANDIDATE_2=%USER_HOME%\AppData\Local\Microsoft\WindowsApps\python3.13.exe"
set "CANDIDATE_3=%USER_HOME%\AppData\Local\anaconda3\python.exe"

set "PYTHON_EXECUTABLE="

for %%P in ("%CANDIDATE_1%" "%CANDIDATE_2%" "%CANDIDATE_3%") do (
    if not defined PYTHON_EXECUTABLE (
        if exist %%P (
            set "PYTHON_EXECUTABLE=%%~P"
        )
    )
)

:: Last resort: fall back to whatever "python" resolves to in PATH
if not defined PYTHON_EXECUTABLE (
    where python >nul 2>nul
    if !errorlevel! equ 0 (
        set "PYTHON_EXECUTABLE=python"
    )
)

if not defined PYTHON_EXECUTABLE (
    echo ERROR: Could not find a Python executable for user "%USERNAME%".
    echo Checked the following paths:
    echo   %CANDIDATE_1%
    echo   %CANDIDATE_2%
    echo   %CANDIDATE_3%
    echo Please edit SEND_EMAIL_ENMA_MARKET_MONITOR.bat and add the correct path.
    pause
    exit /b 1
)

echo Using Python: %PYTHON_EXECUTABLE%
"%PYTHON_EXECUTABLE%" mail_creator_ENMA_market_report.py

endlocal
pause