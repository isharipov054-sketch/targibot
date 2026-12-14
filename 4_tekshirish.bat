@echo off
chcp 65001 >nul
set PYTHONIOENCODING=utf-8
set PYTHONUTF8=1
title Tekshirish
cd /d "%~dp0"
call "%~dp0_python.bat" || (
  pause
  exit /b 1
)
set "KUN=%*"
if not defined KUN set /p "KUN=Faqat bitta kunni tekshirish uchun sanani yozing (masalan 05.12.2026), hammasi uchun shunchaki Enter: "
%PY% sanash.py tekshirish %KUN%
echo.
pause
