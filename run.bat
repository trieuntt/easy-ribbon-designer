@echo off
setlocal EnableDelayedExpansion
chcp 65001 >nul
title Easy Ribbon Designer v5.1.0 - Launcher
echo ==================================================
echo   Easy Ribbon Designer v5.1.0 (Tree-First Lite)
echo ==================================================
echo.

set "PY_EXE="
set "PY_ARGS="

if exist "%~dp0.venv\Scripts\python.exe" (
    set "PY_EXE=%~dp0.venv\Scripts\python.exe"
) else if exist "%~dp0venv\Scripts\python.exe" (
    set "PY_EXE=%~dp0venv\Scripts\python.exe"
)

if not defined PY_EXE (
    where py >nul 2>nul
    if !errorlevel! equ 0 (
        set "PY_EXE=py"
        set "PY_ARGS=-3"
    )
)

if not defined PY_EXE (
    where python >nul 2>nul
    if !errorlevel! equ 0 set "PY_EXE=python"
)

if not defined PY_EXE (
    for %%V in (Python314 Python313 Python312 Python311 Python310) do (
        if not defined PY_EXE if exist "%LocalAppData%\Programs\Python\%%V\python.exe" (
            set "PY_EXE=%LocalAppData%\Programs\Python\%%V\python.exe"
        )
    )
)

if not defined PY_EXE (
    echo [ERROR] Khong tim thay Python. Hay cai dat Python 3.10+ va tick "Add Python to PATH".
    pause
    exit /b 1
)

echo [*] Python: "%PY_EXE%" %PY_ARGS%
"%PY_EXE%" %PY_ARGS% --version

echo [*] Dang khoi dong Easy Ribbon Designer...
"%PY_EXE%" %PY_ARGS% "%~dp0app.py" %*
set "APP_CODE=%errorlevel%"
if not "%APP_CODE%"=="0" pause
exit /b %APP_CODE%
