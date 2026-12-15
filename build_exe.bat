@echo off
rem ============================================================
rem  Wafer Bin Recorder - build a single .exe
rem
rem  Double-click this file to package bin_recorder.py into
rem      dist\WaferBinRecorder-<version>.exe
rem  The .exe runs on a PC without Python.
rem
rem  This PC needs a full Python (with tkinter and pip). The first
rem  run also needs internet access to install PyInstaller.
rem  The real work is done by build_exe.py; this file only finds
rem  Python and starts it. Extra arguments are passed through,
rem  for example:  build_exe.bat --yes
rem ============================================================
setlocal EnableExtensions
cd /d "%~dp0"
set "SCRIPT=%~dp0build_exe.py"
set "PYEXE="

if not exist "%SCRIPT%" goto noscript

rem --- 1. Portable Python inside this folder ---
call :try "%~dp0python\python.exe"
for /d %%D in ("%~dp0*") do call :trydir "%%~fD"

rem --- 2. Python launcher ---
if not defined PYEXE for /f "usebackq delims=" %%P in (`py -3 -c "import sys;print(sys.executable)" 2^>nul`) do call :try "%%P"

rem --- 3. PATH ---
if not defined PYEXE for /f "delims=" %%P in ('where python 2^>nul') do call :try "%%P"

rem --- 4. Common install folders ---
if not defined PYEXE for /d %%D in ("%LocalAppData%\Programs\Python\Python3*") do call :try "%%~fD\python.exe"
if not defined PYEXE for /d %%D in ("%ProgramFiles%\Python3*") do call :try "%%~fD\python.exe"
if not defined PYEXE for /d %%D in ("%SystemDrive%\Python3*") do call :try "%%~fD\python.exe"

if not defined PYEXE goto nopython

"%PYEXE%" "%SCRIPT%" %*
set "RESULT=%ERRORLEVEL%"
echo.
pause
exit /b %RESULT%

rem ------------------------------------------------------------
:trydir
if defined PYEXE exit /b 0
rem Skip the output folders of earlier builds.
if /i "%~nx1"=="dist" exit /b 0
if /i "%~nx1"=="build" exit /b 0
call :try "%~1\python.exe"
call :try "%~1\python\python.exe"
for /d %%E in ("%~1\python*") do call :try "%%~fE\python.exe"
exit /b 0

rem ------------------------------------------------------------
rem  :try "full\path\python.exe"
rem  Sets PYEXE when that Python exists and can import tkinter.
:try
if defined PYEXE exit /b 0
if not exist "%~1" exit /b 0
"%~1" -c "import tkinter" >nul 2>&1
if errorlevel 1 exit /b 0
set "PYEXE=%~1"
exit /b 0

rem ------------------------------------------------------------
:noscript
echo.
echo ============================================================
echo  [ERROR] build_exe.py was not found next to this .bat file.
echo  Keep build_exe.bat, build_exe.py and bin_recorder.py together.
goto fail

:nopython
echo.
echo ============================================================
echo  [ERROR] No usable Python was found on this PC.
echo.
echo  Building the .exe needs a full Python that includes tkinter
echo  and pip. Install Python from python.org, or put a portable
echo  Python in a folder named "python" next to this .bat file.
echo  README.txt has the step-by-step instructions.

:fail
echo ============================================================
echo.
pause
exit /b 1
