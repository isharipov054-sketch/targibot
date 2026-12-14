@echo off
chcp 65001 >nul
set PYTHONIOENCODING=utf-8
cd /d "%~dp0"
where python >nul 2>nul && (python sanash.py tekshirish) || (py -3 sanash.py tekshirish)
echo.
pause
