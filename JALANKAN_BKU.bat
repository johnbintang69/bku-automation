@echo off
chcp 65001 >nul
setlocal
title BKU Otomasi - TK Aisyiyah Bustanul Athfal 02

cd /d "%~dp0"

echo ============================================================
echo   BKU OTOMASI - TK AISYIAH BUSTANUL ATHFAL 02
echo ============================================================
echo.

REM --- Cari Python yang tersedia ---
set "PYEXE="

if exist "%LOCALAPPDATA%\Programs\Python\Python312\python.exe" set "PYEXE=%LOCALAPPDATA%\Programs\Python\Python312\python.exe"
if not defined PYEXE if exist "%LOCALAPPDATA%\Programs\Python\Python311\python.exe" set "PYEXE=%LOCALAPPDATA%\Programs\Python\Python311\python.exe"
if not defined PYEXE if exist "%LOCALAPPDATA%\hermes\hermes-agent\venv\Scripts\python.exe" set "PYEXE=%LOCALAPPDATA%\hermes\hermes-agent\venv\Scripts\python.exe"

if not defined PYEXE (
    echo [ERROR] Python tidak ditemukan di komputer ini.
    echo.
    echo Cukup install sekali:
    echo   1. Buka Microsoft Store, cari "Python 3.12", klik Install
    echo   2. Setelah selesai, jalankan file ini lagi
    echo.
    echo Atau lewat Command Prompt:
    echo   winget install --id Python.Python.3.12 -e
    echo.
    pause
    exit /b 1
)

echo Python : %PYEXE%
"%PYEXE%" --version
echo.

REM --- Pastikan openpyxl terpasang ---
"%PYEXE%" -c "import openpyxl" >nul 2>&1
if errorlevel 1 (
    echo [SETUP] Memasang library openpyxl, mohon tunggu...
    "%PYEXE%" -m pip install openpyxl --quiet
    if errorlevel 1 (
        echo [ERROR] Gagal memasang openpyxl. Periksa koneksi internet.
        pause
        exit /b 1
    )
)

REM --- Cek file input ---
if not exist "transaksi_input.xlsx" if not exist "transaksi_input.json" (
    echo [ERROR] File input tidak ditemukan.
    echo Isi dulu transaksi di "transaksi_input.xlsx" ^(sheet Transaksi^).
    echo.
    pause
    exit /b 1
)

echo ------------------------------------------------------------
"%PYEXE%" bku_automation_v2.py
set "RC=%ERRORLEVEL%"
echo ------------------------------------------------------------
echo.

if not "%RC%"=="0" (
    echo [GAGAL] Terjadi kesalahan. Baca pesan di atas.
    echo.
    pause
    exit /b %RC%
)

echo Membuka folder hasil...
start "" "%~dp0"
echo.
echo Selesai. File hasil ada di folder ini ^(nama diawali "BKU_TK_ABA_02_Otomatis"^).
echo.
pause