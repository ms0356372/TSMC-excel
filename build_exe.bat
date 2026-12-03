@echo off
setlocal EnableExtensions
cd /d "%~dp0"
chcp 65001 >nul 2>nul
set "PYTHONIOENCODING=utf-8"
color 07
cls
echo ========================================
echo Excel Transform Tool - Windows EXE Build
echo ========================================
echo.

echo [1] 快速打包（預設）
echo [2] 完整打包
echo [0] 離開
set "BUILD_MODE="
set /p "BUILD_MODE=請選擇 [1]: "
setlocal EnableDelayedExpansion
if not defined BUILD_MODE set "BUILD_MODE=1"
if "!BUILD_MODE!"=="0" exit /b 0
set "BUILD_ARG="
if "!BUILD_MODE!"=="2" set "BUILD_ARG=--full"
if not "!BUILD_MODE!"=="1" if not "!BUILD_MODE!"=="2" (
    echo [失敗] 請輸入 1、2 或 0。
    pause
    exit /b 1
)
endlocal & set "BUILD_ARG=%BUILD_ARG%"
echo.

set "PYTHON_CMD="
py -3 --version >nul 2>nul
if not errorlevel 1 set "PYTHON_CMD=py -3"
if not defined PYTHON_CMD (
    python --version >nul 2>nul
    if not errorlevel 1 set "PYTHON_CMD=python"
)

if not defined PYTHON_CMD (
    echo [FAILED] Python was not found. Please install Python 3.13 or a compatible version.
    cmd /d /a /c "echo [FAILED] Python was not found." >>"build_log.txt"
    echo.
    pause
    exit /b 1
)

%PYTHON_CMD% build_windows.py %BUILD_ARG%
set "BUILD_EXIT=%ERRORLEVEL%"
echo.
if not "%BUILD_EXIT%"=="0" (
    echo ========================================
    echo BUILD FAILED - see build_log.txt
    echo ========================================
) else (
    echo ========================================
    echo BUILD SUCCESS
    echo ========================================
)
echo.
pause
exit /b %BUILD_EXIT%
