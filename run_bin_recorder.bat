@echo off
rem ============================================================
rem  Wafer Bin Recorder v4.1 - launcher
rem
rem  Double-click this file to start the program.
rem  It looks for a Python that has tkinter, in this order:
rem    1. A portable Python placed inside this folder
rem       (python\python.exe, or any sub-folder such as WPy64-xxxx)
rem    2. The "py" launcher of an installed Python
rem    3. python.exe found in PATH
rem    4. Common install folders
rem  See README.txt for how to add a portable Python.
rem ============================================================
setlocal EnableExtensions
cd /d "%~dp0"
set "APP=%~dp0bin_recorder.py"
set "PYEXE="
set "NOTK="

if not exist "%APP%" goto noapp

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

rem Use pythonw.exe when it exists so no black console window stays open.
for %%F in ("%PYEXE%") do set "PYDIR=%%~dpF"
set "RUN=%PYEXE%"
if exist "%PYDIR%pythonw.exe" set "RUN=%PYDIR%pythonw.exe"
echo Starting with: "%RUN%"
start "" "%RUN%" "%APP%"
exit /b 0

rem ------------------------------------------------------------
:trydir
if defined PYEXE exit /b 0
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
if errorlevel 1 goto try_bad
set "PYEXE=%~1"
exit /b 0
:try_bad
rem The Microsoft Store placeholder is not a real Python, so do not report it.
echo "%~1" | find /i "WindowsApps" >nul
if errorlevel 1 set "NOTK=%~1"
exit /b 0

rem ------------------------------------------------------------
:noapp
echo.
echo ============================================================
echo  [ERROR] bin_recorder.py was not found next to this .bat file.
echo  Keep run_bin_recorder.bat and bin_recorder.py in the same folder.
goto fail

:nopython
echo.
echo ============================================================
if defined NOTK goto notk
echo  [ERROR] No Python was found on this PC.
echo.
echo  Fix: put a portable Python that includes tkinter in a folder
echo       named "python" next to this .bat file, or install Python.
echo  README.txt has the step-by-step instructions.
goto fail

:notk
echo  [ERROR] Python was found, but it cannot load tkinter:
echo    %NOTK%
echo.
echo  The official "embeddable" zip from python.org has no tkinter.
echo  Use a full Python instead. README.txt has the instructions.

:fail
echo ============================================================
echo.
if exist "%~dp0README.txt" start "" notepad "%~dp0README.txt"
pause
exit /b 1
