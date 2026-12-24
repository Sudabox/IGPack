@echo off
rem  Cambridge Question Pack - double-click this file to open the window.
rem  It checks for PyMuPDF first, and only installs it when it is really missing.
rem  The install is tried without the heavy extra packages first (--no-deps);
rem  if the library then does not work, it installs it normally with everything.
setlocal
chcp 65001 >nul
cd /d "%~dp0"

rem ---------- 1. is Python here? -------------------------------------
set "PY="
where py >nul 2>nul
if not errorlevel 1 set "PY=py -3"
if not defined PY (
    where python >nul 2>nul
    if not errorlevel 1 set "PY=python"
)
if not defined PY goto :no_python
%PY% -c "import sys" >nul 2>nul
if errorlevel 1 goto :no_python

rem ---------- 2. is PyMuPDF already installed? ----------------------
call :lib_ok
if not errorlevel 1 goto :have_lib

echo.
echo   PyMuPDF مش متسطّبة. هتتسطّب مرة واحدة بس، وبعد كده الملف مش هيسأل تاني.
echo.
echo   بنسطّبها من غير الباكدجات الزيادة الاول (تحميل أخف) ...
%PY% -m pip install --disable-pip-version-check --no-deps pymupdf
call :lib_ok
if not errorlevel 1 goto :installed

echo.
echo   النسخة الخفيفة مش كفاية، بنسطّبها بالحاجات التابعة ليها ...
%PY% -m pip install --disable-pip-version-check pymupdf
call :lib_ok
if not errorlevel 1 goto :installed

echo.
echo   التسطيب مكمّلش. اكتب السطر ده بنفسك في نافذة أوامر وبعدين شغّل الملف تاني:
echo       %PY% -m pip install pymupdf
echo.
pause
exit /b 1

:installed
echo   تم تسطيب PyMuPDF.
echo.
goto :launch

:have_lib
echo   PyMuPDF موجودة - مفيش تحميل، بنكمّل على طول.
echo.

:launch
if not exist "%~dp0cambridge_pack_gui.py" (
    echo.
    echo   الملف cambridge_pack_gui.py مش موجود جنب الـbat ده.
    echo.
    pause
    exit /b 1
)
%PY% "%~dp0cambridge_pack_gui.py"
if errorlevel 1 (
    echo.
    echo   الواجهة قفلت بخطأ. النص اللي فوق بيقول السبب.
    echo.
    pause
)
endlocal
exit /b 0

rem ---------- helpers ------------------------------------------------
:lib_ok
rem  The pack script accepts either name, and must be able to open a PDF.
%PY% -c "import pymupdf; pymupdf.open()" >nul 2>nul
if not errorlevel 1 exit /b 0
%PY% -c "import fitz; fitz.open()" >nul 2>nul
if not errorlevel 1 exit /b 0
exit /b 1

:no_python
echo.
echo   بايثون مش متسطّب على الجهاز ده.
echo   نزّله مرة واحدة من:  https://www.python.org/downloads/
echo   ومهم جداً وقت التسطيب: علّم على "Add python.exe to PATH".
echo   وبعد ما يخلص، شغّل الملف ده تاني.
echo.
echo   Python was not found. Install it from python.org and tick "Add python.exe to PATH".
echo.
pause
exit /b 1
