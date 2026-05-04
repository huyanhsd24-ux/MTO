@echo off
setlocal enabledelayedexpansion
title MTO Converter - CSV to Excel

set SCRIPT_DIR=%~dp0
set SCRIPT=%SCRIPT_DIR%mto2xlsx.py
set HELPER=%SCRIPT_DIR%_pick_file.py

:: Kiem tra mto2xlsx.py
if not exist "%SCRIPT%" (
    echo [LOI] Khong tim thay mto2xlsx.py trong: %SCRIPT_DIR%
    pause
    exit /b 1
)

:: ------------------------------------------------
:: Neu co file(s) keo tha vao -> xu ly truc tiep
:: ------------------------------------------------
if not "%~1"=="" (
    set COUNT=0
    set ERRORS=0
    echo.
    echo ================================================
    echo   MTO Converter - Dang xu ly nhieu file...
    echo ================================================
    echo.
    :LOOP_ARGS
    if "%~1"=="" goto DONE_ARGS
    set CSV_FILE=%~1
    echo [!COUNT!] Xu ly: !CSV_FILE!
    python "%SCRIPT%" "!CSV_FILE!"
    if !errorlevel! equ 0 (
        set /a COUNT+=1
        set XLSX=!CSV_FILE:.csv=.xlsx!
        set XLSX=!XLSX:.CSV=.xlsx!
        echo     -> OK: !XLSX!
    ) else (
        set /a ERRORS+=1
        echo     -> LOI: Kiem tra lai file nay
    )
    echo.
    shift
    goto LOOP_ARGS
    :DONE_ARGS
    echo ================================================
    echo   Hoan thanh: !COUNT! file thanh cong, !ERRORS! loi
    echo ================================================
    pause
    exit /b 0
)

:: ------------------------------------------------
:: Khong co file keo tha -> mo hop thoai chon nhieu file
:: ------------------------------------------------

:: Tao Python helper chon nhieu file
echo import tkinter as tk > "%HELPER%"
echo from tkinter import filedialog >> "%HELPER%"
echo root = tk.Tk() >> "%HELPER%"
echo root.withdraw() >> "%HELPER%"
echo files = filedialog.askopenfilenames( >> "%HELPER%"
echo     title='Chon file CSV MTO (giu Ctrl de chon nhieu file)', >> "%HELPER%"
echo     filetypes=[('CSV files','*.csv'),('All files','*.*')] >> "%HELPER%"
echo ) >> "%HELPER%"
echo for f in files: >> "%HELPER%"
echo     print(f) >> "%HELPER%"

:: Chay helper - moi dong la 1 file
set FILELIST=%SCRIPT_DIR%_filelist.tmp
python "%HELPER%" > "%FILELIST%"
del "%HELPER%" 2>nul

:: Kiem tra co file duoc chon khong
for %%A in ("%FILELIST%") do set FSIZE=%%~zA
if !FSIZE! equ 0 (
    del "%FILELIST%" 2>nul
    echo Khong chon file. Thoat.
    pause
    exit /b 0
)

:: Xu ly tung file trong danh sach
set COUNT=0
set ERRORS=0
echo.
echo ================================================
echo   MTO Converter - Dang xu ly...
echo ================================================
echo.

for /f "usebackq delims=" %%F in ("%FILELIST%") do (
    set CSV_FILE=%%F
    echo Xu ly: !CSV_FILE!
    python "%SCRIPT%" "!CSV_FILE!"
    if !errorlevel! equ 0 (
        set /a COUNT+=1
        set XLSX=!CSV_FILE:.csv=.xlsx!
        set XLSX=!XLSX:.CSV=.xlsx!
        echo   -> OK: !XLSX!
        :: Tu dong mo file Excel
        if exist "!XLSX!" start "" "!XLSX!"
    ) else (
        set /a ERRORS+=1
        echo   -> LOI: !CSV_FILE!
    )
    echo.
)

del "%FILELIST%" 2>nul

echo ================================================
echo   Hoan thanh!
echo   Thanh cong : !COUNT! file
if !ERRORS! gtr 0 echo   Loi       : !ERRORS! file
echo ================================================
echo.
pause
endlocal
