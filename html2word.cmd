@echo off
rem DOCHTML-BD: drop HTML files (and, if you like, the Word document they should go into) on this file.
rem The result (.docm) is written next to the document, or next to the first page, and opens in Word.
rem Needs Python 3.9 or newer (https://www.python.org/downloads/); nothing else.
setlocal
set "DH_PY="
where py >/dev/null 2>/dev/null && set "DH_PY=py -3"
if not defined DH_PY where python >/dev/null 2>/dev/null && set "DH_PY=python"
if not defined DH_PY goto nopython
if "%~1"=="" goto usage
%DH_PY% "%~dp0scripts\html2word.py" --open %*
set DH_RC=%ERRORLEVEL%
echo.
pause
exit /b %DH_RC%
:usage
%DH_PY% "%~dp0scripts\html2word.py" --help
echo.
echo Drop an .html file (or a folder with index.html) on this file. A .docx dropped with it is the document the page goes into.
pause
exit /b 2
:nopython
echo Python 3.9 or newer is needed: https://www.python.org/downloads/
pause
exit /b 1
