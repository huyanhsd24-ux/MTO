@echo off
chcp 65001 >nul
echo ============================================
echo   MTO Extraction - DWG Files
echo ============================================
echo.

REM Tim Python
set PYTHON=
for %%p in (python python3) do (
    if not defined PYTHON (
        %%p --version >nul 2>&1 && set PYTHON=%%p
    )
)
if not defined PYTHON (
    echo [LOI] Khong tim thay Python. Vui long cai dat Python 3.x
    echo      https://www.python.org/downloads/
    pause
    exit /b 1
)

REM Kiem tra openpyxl
%PYTHON% -c "import openpyxl" >nul 2>&1
if errorlevel 1 (
    echo [THONG BAO] Dang cai openpyxl...
    %PYTHON% -m pip install openpyxl
)

REM Chay script
echo [CHAY] %PYTHON% mto_from_dwg.py
echo.
%PYTHON% "%~dp0mto_from_dwg.py" %*

echo.
echo ============================================
pause
