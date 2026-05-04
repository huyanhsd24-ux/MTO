@echo off
setlocal enabledelayedexpansion
title MTO Merge - Gop nhieu file CSV thanh 1 Excel

set SCRIPT_DIR=%~dp0
set SCRIPT=%SCRIPT_DIR%mto_merge.py
set HELPER=%SCRIPT_DIR%_pick_files.py

:: Kiem tra script
if not exist "%SCRIPT%" (
    echo [LOI] Khong tim thay mto_merge.py trong: %SCRIPT_DIR%
    pause
    exit /b 1
)

:: Neu co file keo tha vao
if not "%~1"=="" (
    echo.
    echo ================================================
    echo   MTO Merge - Gop file CSV
    echo ================================================
    python "%SCRIPT%" %*
    if !errorlevel! equ 0 (
        echo.
        echo   THANH CONG! File MTO_TONG_HOP.xlsx da duoc tao.
    )
    pause
    exit /b 0
)

:: Khong co file -> mo hop thoai chon nhieu file
echo import tkinter as tk > "%HELPER%"
echo from tkinter import filedialog >> "%HELPER%"
echo root = tk.Tk() >> "%HELPER%"
echo root.withdraw() >> "%HELPER%"
echo files = filedialog.askopenfilenames( >> "%HELPER%"
echo     title='Chon cac file CSV MTO can gop (giu Ctrl chon nhieu)', >> "%HELPER%"
echo     filetypes=[('CSV files','*.csv'),('All files','*.*')] >> "%HELPER%"
echo ) >> "%HELPER%"
echo for f in files: >> "%HELPER%"
echo     print(f) >> "%HELPER%"

set FILELIST=%SCRIPT_DIR%_filelist.tmp
python "%HELPER%" > "%FILELIST%"
del "%HELPER%" 2>nul

for %%A in ("%FILELIST%") do set FSIZE=%%~zA
if !FSIZE! equ 0 (
    del "%FILELIST%" 2>nul
    echo Khong chon file. Thoat.
    pause
    exit /b 0
)

:: Build danh sach file
set FILES=
for /f "usebackq delims=" %%F in ("%FILELIST%") do (
    set FILES=!FILES! "%%F"
)
del "%FILELIST%" 2>nul

echo.
echo ================================================
echo   MTO Merge - Dang gop cac file...
echo ================================================
echo.

python "%SCRIPT%"%FILES%

if !errorlevel! equ 0 (
    echo.
    echo ================================================
    echo   THANH CONG!
    echo   File MTO_TONG_HOP.xlsx da duoc tao va mo len.
    echo ================================================
) else (
    echo.
    echo [LOI] Kiem tra lai cac file CSV.
)

echo.
pause
endlocal
