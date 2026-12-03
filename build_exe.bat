@echo off
setlocal
cd /d "%~dp0" || goto directory_error

set "PYTHON_CMD=py -3"
%PYTHON_CMD% --version >nul 2>&1
if not errorlevel 1 goto build
set "PYTHON_CMD=python"
%PYTHON_CMD% --version >nul 2>&1
if errorlevel 1 goto python_error

:build
%PYTHON_CMD% build_windows.py --interactive
set "BUILD_EXIT=%ERRORLEVEL%"
goto finish

:directory_error
echo [FAILED] Cannot open the project directory.
set "BUILD_EXIT=1"
goto finish

:python_error
echo [FAILED] Python was not found. Install Python 3 or check PATH.
set "BUILD_EXIT=1"

:finish
pause
endlocal & exit /b %BUILD_EXIT%
