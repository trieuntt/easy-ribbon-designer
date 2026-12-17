@echo off
setlocal EnableDelayedExpansion
title Office Ribbon Studio - Nuitka Builder
cd /d "%~dp0"
chcp 65001 >nul

echo ====================================================================
echo   Office Ribbon Studio - Nuitka Onefile EXE Builder
echo   Theo doi chi tiet 5 buoc bien dich ^& luu log tai build.log
echo ====================================================================
echo.

set "PY_EXE="
set "PY_ARGS="

REM 1. Uu tien virtualenv cua du an neu co
if exist "%~dp0.venv\Scripts\python.exe" (
    set "PY_EXE=%~dp0.venv\Scripts\python.exe"
) else if exist "%~dp0venv\Scripts\python.exe" (
    set "PY_EXE=%~dp0venv\Scripts\python.exe"
)

REM 2. Thu python tren PATH
if not defined PY_EXE (
    where python >nul 2>nul
    if !errorlevel! equ 0 set "PY_EXE=python"
)

REM 3. Thu py launcher
if not defined PY_EXE (
    where py >nul 2>nul
    if !errorlevel! equ 0 (
        set "PY_EXE=py"
        set "PY_ARGS=-3"
    )
)

REM 4. Thu duong dan mac dinh Python cua nguoi dung (an toan voi khoang trang)
if not defined PY_EXE (
    for %%V in (Python314 Python313 Python312 Python311 Python310) do (
        if not defined PY_EXE if exist "%LocalAppData%\Programs\Python\%%V\python.exe" (
            set "PY_EXE=%LocalAppData%\Programs\Python\%%V\python.exe"
        )
    )
)

if not defined PY_EXE (
    echo [ERROR] Khong tim thay Python tren he thong!
    echo Vui long cai dat Python 3.10 tro len tu python.org.
    echo.
    pause
    exit /b 1
)

echo [*] Python su dung : "%PY_EXE%" %PY_ARGS%
echo [*] Script build   : "%~dp0build.py"
echo [*] Thu muc dich   : "%~dp0dist\OfficeRibbonStudio.exe"
echo.

"%PY_EXE%" %PY_ARGS% "%~dp0build.py" %*
set "BUILD_CODE=%errorlevel%"

echo.
if %BUILD_CODE% equ 0 (
    echo [OK] Build hoan tat thanh cong! File EXE nam trong thu muc dist\.
) else (
    echo [!] Build that bai voi ma loi: %BUILD_CODE%
)

if not exist "%~dp0build.log" goto no_log
echo [*] Chi tiet tien do da duoc ghi tai: "%~dp0build.log"
echo.
:log_menu
set "USER_ACT="
set /p "USER_ACT=Nhap [C] Copy log, [M] Mo build.log, [D] Mo thu muc dist, hoac Enter de thoat: "
if /i "!USER_ACT!"=="C" (
    clip < "%~dp0build.log"
    echo [+] Da copy toan bo noi dung build.log vao Clipboard!
    goto log_menu
)
if /i "!USER_ACT!"=="M" (
    start "" notepad "%~dp0build.log"
    goto log_menu
)
if /i "!USER_ACT!"=="D" (
    if exist "%~dp0dist" start "" explorer "%~dp0dist"
    goto log_menu
)
exit /b %BUILD_CODE%

:no_log
echo.
echo Nhan phim bat ky de dong cua so...
pause >nul
exit /b %BUILD_CODE%
