@echo off
chcp 65001 >nul
set PYTHONIOENCODING=utf-8
title O'rnatish
cd /d "%~dp0"
call "%~dp0_python.bat" >nul
if not defined PY (
  echo Mos Python 3.12 topilmadi, o'rnatishga urinib ko'ramiz...
  py install 3.12
)
call "%~dp0_python.bat" || (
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
