@echo off
rem Mos Python versiyasini topadi (3.11-3.14). Natija: PY o'zgaruvchisi.
rem Python 3.15 va undan yangisi hozircha mos emas: matn o'qish kutubxonasi (onnxruntime) ular uchun chiqmagan.
set "PY="
where py >nul 2>nul || goto :python_buyrugi
for %%V in (3.12 3.13 3.14 3.11) do (
  if not defined PY (
    py -%%V -c "import sys" >nul 2>nul && set "PY=py -%%V"
  )
)
if defined PY exit /b 0
:python_buyrugi
where python >nul 2>nul || goto :topilmadi
python -c "import sys; sys.exit(0 if (3,11)<=sys.version_info[:2]<=(3,14) else 1)" >nul 2>nul && set "PY=python"
if defined PY exit /b 0
:topilmadi
echo.
echo XATO: mos Python topilmadi.
echo Bu dastur uchun Python 3.12 kerak (3.15 va undan yangisi hozircha ishlamaydi).
echo python.org saytidan Python 3.12 ni yuklab o'rnating ("Windows installer (64-bit)").
echo O'rnatishda "Add python.exe to PATH" belgisini qo'ying.
echo Python 3.15 ni o'chirish shart emas: dastur 3.12 ni o'zi topib ishlatadi.
echo.
exit /b 1
