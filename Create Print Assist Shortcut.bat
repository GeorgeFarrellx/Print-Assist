@echo off
rem Puts Print Assist on the desktop, replacing any shortcut of that name. If Print Assist is pinned to the
rem taskbar, that icon is updated too. Run it again after moving the Print Assist folder.
setlocal EnableExtensions
title Create Print Assist Shortcut

rem Find a Python that has everything Print Assist needs.
set "PYTHON_EXE="
call :try "%LOCALAPPDATA%\Python\bin\python.exe"
if not defined PYTHON_EXE for /d %%D in ("%LOCALAPPDATA%\Programs\Python\Python*") do call :try "%%D\python.exe"
if not defined PYTHON_EXE for /f "delims=" %%P in ('py -3 -c "import sys; print(sys.executable)" 2^>nul') do call :try "%%P"
if not defined PYTHON_EXE for /f "delims=" %%P in ('python -c "import sys; print(sys.executable)" 2^>nul') do call :try "%%P"
if not defined PYTHON_EXE (
    echo Print Assist isn't fully installed on this PC yet.
    echo Run "Install Print Assist Dependencies.bat" first, then run this file again.
    goto :failed
)

pushd "%~dp0"
"%PYTHON_EXE%" -m print_assist.make_shortcut
if errorlevel 1 (
    popd
    goto :failed
)
popd
echo.
if not "%PRINT_ASSIST_NO_PAUSE%"=="1" pause
exit /b 0

:failed
echo.
echo The shortcut could not be created.
if not "%PRINT_ASSIST_NO_PAUSE%"=="1" pause
exit /b 1

:try
if defined PYTHON_EXE exit /b 0
if not exist "%~1" exit /b 0
"%~1" -c "import sys; from importlib.util import find_spec; sys.exit(not all(map(find_spec, ('fitz', 'PIL', 'win32com', 'tkinterdnd2'))))" >nul 2>&1
if not errorlevel 1 set "PYTHON_EXE=%~1"
exit /b 0
