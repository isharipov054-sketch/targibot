@echo off
chcp 65001 >nul
set PYTHONIOENCODING=utf-8
set PYTHONUTF8=1
title Telegramga kirish
cd /d "%~dp0"
call "%~dp0_python.bat" || (
  pause
  exit /b 1
)
%PY% sanash.py kirish
echo.
pause
