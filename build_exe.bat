@echo off
setlocal EnableDelayedExpansion
title Office Ribbon Studio - Nuitka Builder
cd /d "%~dp0"
chcp 65001 >nul

echo ========================================================
echo   Office Ribbon Studio v3.0 - Nuitka Builder
echo ========================================================
echo.

set "PY_CMD="

REM 1. Thu python tren PATH
where python >nul 2>nul
if %errorlevel% equ 0 (
    set "PY_CMD=python"
)

REM 2. Thu py launcher
if not defined PY_CMD (
    where py >nul 2>nul
    if not errorlevel 1 set "PY_CMD=py -3"
)

REM 3. Thu duong dan mac dinh Python 3.12 cua nguoi dung
if not defined PY_CMD (
    if exist "%LocalAppData%\Programs\Python\Python312\python.exe" (
        set "PY_CMD=%LocalAppData%\Programs\Python\Python312\python.exe"
    )
)

if not defined PY_CMD (
    echo [ERROR] Khong tim thay Python tren he thong!
    echo Vui long cai dat Python 3.10 tro len tu python.org.
    echo.
    pause
    exit /b 1
)

echo [*] Python duoc su dung: %PY_CMD%
echo [*] Dang khoi chay qua trinh bien dich bang Nuitka...
echo.

%PY_CMD% "%~dp0build.py"
set "BUILD_CODE=%errorlevel%"

echo.
if %BUILD_CODE% equ 0 (
    echo [*] Tien trinh da hoan tat thanh cong!
) else (
    echo [!] Tien trinh that bai voi ma loi: %BUILD_CODE%
)

if not exist "%~dp0build.log" goto no_log
echo [*] Log da duoc luu tai: "%~dp0build.log"
echo.
:log_menu
set "USER_ACT="
set /p "USER_ACT=Nhap [C] de copy log vao Clipboard, [M] de mo build.log, hoac Enter de thoat: "
if /i "!USER_ACT!"=="C" (
    clip < "%~dp0build.log"
    echo [+] Da copy toan bo noi dung build.log vao Clipboard!
    goto log_menu
)
if /i "!USER_ACT!"=="M" (
    start "" notepad "%~dp0build.log"
    goto log_menu
)
exit /b %BUILD_CODE%

:no_log
echo.
echo Nhan phim bat ky de dong cua so...
pause >nul
exit /b %BUILD_CODE%
