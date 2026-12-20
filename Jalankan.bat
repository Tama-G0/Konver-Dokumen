@echo off
chcp 65001 >nul
title DokuKonverter
cd /d "%~dp0"

set PY=
where py >nul 2>nul && set PY=py -3
if not defined PY ( where python >nul 2>nul && set PY=python )
if not defined PY (
  echo.
  echo  Python belum terpasang di komputer ini.
  echo  1. Unduh dari https://www.python.org/downloads/
  echo  2. Saat instalasi, CENTANG "Add python.exe to PATH"
  echo  3. Lalu klik dua kali Jalankan.bat lagi.
  echo.
  start https://www.python.org/downloads/
  pause
  exit /b 1
)

if not exist ".venv\Scripts\python.exe" (
  echo Menyiapkan aplikasi untuk pertama kali, mohon tunggu beberapa menit...
  %PY% -m venv .venv || ( echo Gagal membuat lingkungan Python. & pause & exit /b 1 )
  ".venv\Scripts\python.exe" -m pip install --upgrade pip -q
)
echo Memeriksa komponen aplikasi...
".venv\Scripts\python.exe" -m pip install -r requirements.txt -q --disable-pip-version-check || ( echo Gagal memasang komponen. Periksa koneksi internet. & pause & exit /b 1 )

".venv\Scripts\python.exe" app.py
pause
