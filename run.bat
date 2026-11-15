@echo off
chcp 65001 >nul
title Office Ribbon Studio v3.0 - Launcher
echo ==================================================
echo   Office Ribbon Studio v3.0
echo   Office Ribbon UI Designer, XML Editor ^& VBA Macro Manager
echo ==================================================
echo.

set "PY_CMD="

REM 1. Thu bang py launcher
py -3 --version >nul 2>nul
if %errorlevel% equ 0 set "PY_CMD=py -3"

REM 2. Thu bang python tren PATH
REM    (trong khoi ngoac, %errorlevel% bi doc luc parse -> dung "if not errorlevel 1")
if not defined PY_CMD (
    where python >nul 2>nul
    if not errorlevel 1 set "PY_CMD=python"
)

REM 3. Thu duong dan mac dinh Python 3.12
if not defined PY_CMD (
    if exist "%LocalAppData%\Programs\Python\Python312\python.exe" (
        set "PY_CMD=%LocalAppData%\Programs\Python\Python312\python.exe"
    )
)

if not defined PY_CMD (
    echo [ERROR] Khong tim thay Python. Hay cai dat Python 3.10+ va tick vao "Add Python to PATH".
    pause
    exit /b 1
)

echo [*] Python: %PY_CMD%
%PY_CMD% --version

echo.
echo [*] Dang kiem tra thu vien...
REM Khong tu cai goi moi lan chay: chi kiem tra, cai dat la buoc rieng dung version da ghim.
%PY_CMD% -c "import PIL" >nul 2>nul
if errorlevel 1 (
    echo [ERROR] Thieu thu vien Pillow. Cai dat MOT LAN bang lenh:
    echo         %PY_CMD% -m pip install -r "%~dp0requirements.txt"
    pause
    exit /b 1
)

REM Tao icon da do phan giai neu chua co
if not exist "%~dp0assets\app.ico" (
    echo [*] Dang tao icon chuan da phan giai...
    %PY_CMD% "%~dp0make_icon.py"
)

echo.
echo [*] Dang khoi dong Office Ribbon Studio...
start "" %PY_CMD% "%~dp0app.py"
