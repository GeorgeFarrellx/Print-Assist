@echo off
setlocal EnableExtensions
title Install Print Assist Dependencies

set "APP_DIR=%~dp0"
set "REQUIREMENTS_FILE=%APP_DIR%requirements.txt"
set "PYTHON_EXE="

echo Print Assist dependency installer
echo ================================
echo.

if not exist "%REQUIREMENTS_FILE%" (
    echo ERROR: requirements.txt was not found in:
    echo        "%APP_DIR%"
    goto :failed
)

rem Prefer the per-user Python locations used by the Print Assist shortcut.
if exist "%LOCALAPPDATA%\Python\bin\python.exe" (
    set "PYTHON_EXE=%LOCALAPPDATA%\Python\bin\python.exe"
)

if not defined PYTHON_EXE (
    for /d %%D in ("%LOCALAPPDATA%\Programs\Python\Python*") do (
        if exist "%%D\python.exe" set "PYTHON_EXE=%%D\python.exe"
    )
)

rem Fall back to a Python launcher or interpreter available on PATH.
if not defined PYTHON_EXE (
    for /f "delims=" %%P in ('py -3 -c "import sys; print(sys.executable)" 2^>nul') do (
        if not defined PYTHON_EXE set "PYTHON_EXE=%%P"
    )
)

if not defined PYTHON_EXE (
    for /f "delims=" %%P in ('python -c "import sys; print(sys.executable)" 2^>nul') do (
        if not defined PYTHON_EXE set "PYTHON_EXE=%%P"
    )
)

if not defined PYTHON_EXE (
    echo ERROR: Python 3 was not found.
    echo Install Python from https://www.python.org/downloads/windows/ and try again.
    goto :failed
)

echo Using Python:
echo   "%PYTHON_EXE%"
echo.

"%PYTHON_EXE%" -m pip --version >nul 2>&1
if errorlevel 1 (
    echo Installing pip...
    "%PYTHON_EXE%" -m ensurepip --upgrade --user
    if errorlevel 1 goto :failed
)

echo Updating pip for the current Windows user...
"%PYTHON_EXE%" -m pip install --user --upgrade pip
if errorlevel 1 goto :failed

echo.
echo Installing Print Assist dependencies for the current Windows user...
rem No --upgrade here: packages that already meet requirements.txt are left
rem alone, so other programs using the same Python are not disturbed.
"%PYTHON_EXE%" -m pip install --user -r "%REQUIREMENTS_FILE%"
if errorlevel 1 goto :failed

echo.
echo Checking the installed packages...
"%PYTHON_EXE%" -c "import fitz, tkinterdnd2, PIL, win32com.client; print('PyMuPDF', fitz.VersionBind, '| Pillow', PIL.__version__)"
if errorlevel 1 goto :failed

echo.
echo SUCCESS: All Print Assist dependencies are installed.
echo Run "Create Print Assist Shortcut.bat" next if you haven't already.
echo Close and reopen Print Assist before using drag-and-drop.
echo.
pause
exit /b 0

:failed
echo.
echo INSTALLATION FAILED. Review the error shown above.
echo.
pause
exit /b 1
