@echo off
chcp 65001 >nul
set PYTHONIOENCODING=utf-8
set PYTHONUTF8=1
title Screenshotlarni sanash
cd /d "%~dp0"
set "PY="
where py >nul 2>nul && set "PY=py -3"
if not defined PY (where python >nul 2>nul && set "PY=python")
if not defined PY (
  echo Python topilmadi. QOLLANMA.txt dagi 1-qadamni bajaring.
  pause
  exit /b 1
)
%PY% sanash.py sanash
echo.
pause
