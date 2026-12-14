@echo off
chcp 65001 >nul
set PYTHONIOENCODING=utf-8
cd /d "%~dp0"
echo Kerakli dasturlar o'rnatilmoqda, bu bir necha daqiqa oladi...
where python >nul 2>nul && (python -m pip install --upgrade pip) || (py -3 -m pip install --upgrade pip)
where python >nul 2>nul && (python -m pip install -r requirements.txt) || (py -3 -m pip install -r requirements.txt)
echo.
pause
