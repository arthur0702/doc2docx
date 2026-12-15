@echo off
rem Launches the doc2docx GUI. Files or folders can also be dropped onto this file.
rem ASCII only: cmd.exe misreads non-ASCII text when the code page differs.
setlocal
set "GUI=%~dp0doc2docx_gui.py"
if not exist "%GUI%" goto missing
if not exist "%~dp0doc2docx.py" goto missing

set "CHECK=import sys, tkinter; sys.exit(sys.version_info < (3, 8))"
set "PY="
set "PYW="
call :try "py -3" "pyw -3"
if not defined PY call :try "python" "pythonw"
if not defined PY goto nopython

%PY% -c "import win32com.client" >nul 2>&1
if errorlevel 1 call :pywin32

start "" %PYW% "%GUI%" %*
exit /b 0

:try
%~1 -c "%CHECK%" >nul 2>&1
if not "%errorlevel%"=="0" exit /b 0
set "PY=%~1"
set "PYW=%~2"
exit /b 0

:pywin32
echo.
echo The Python package "pywin32" is needed to convert with Microsoft Word.
echo Without it, only LibreOffice can be used.
echo.
choice /c YN /m "Install pywin32 now"
if not "%errorlevel%"=="1" exit /b 0
%PY% -m pip install pywin32
if errorlevel 1 (
    echo.
    echo Installation failed. See the message above.
    pause
)
exit /b 0

:nopython
echo.
echo Python 3.8 or later with tkinter was not found.
echo Install it from https://www.python.org/downloads/windows/
echo and tick "Add python.exe to PATH" during setup.
echo.
pause
exit /b 1

:missing
echo.
echo doc2docx.py and doc2docx_gui.py must be in the same folder as this file.
echo If you opened this from inside a ZIP, extract the ZIP first.
echo.
pause
exit /b 1
