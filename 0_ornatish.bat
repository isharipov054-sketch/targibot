@echo off
chcp 65001 >nul
set PYTHONIOENCODING=utf-8
title O'rnatish
cd /d "%~dp0"
set "PY="
where py >nul 2>nul && set "PY=py -3"
if not defined PY (where python >nul 2>nul && set "PY=python")
if not defined PY (
  echo Python topilmadi. QOLLANMA.txt dagi 1-qadamni bajaring: python.org dan Python 3.12 o'rnating
  echo va o'rnatishda "Add python.exe to PATH" belgisini qo'ying.
  pause
  exit /b 1
)
%PY% --version
echo Kerakli dasturlar o'rnatilmoqda, bu 5-10 daqiqa oladi...
%PY% -m pip install --upgrade pip
%PY% -m pip install --upgrade -r requirements.txt
if errorlevel 1 (
  echo.
  echo XATO: o'rnatish tugamadi. Internetni tekshirib, qayta ishga tushiring.
  echo Yana xato bo'lsa, oynadagi yozuvni rasmga olib dasturchiga yuboring.
  pause
  exit /b 1
)
if not exist sozlamalar.ini copy sozlamalar_namuna.ini sozlamalar.ini >nul
echo.
echo Tayyor. Endi sozlamalar.ini ga api_id va api_hash ni yozing (QOLLANMA.txt, 3-qadam).
pause
