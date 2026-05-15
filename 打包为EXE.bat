@echo off
setlocal EnableExtensions EnableDelayedExpansion
cd /d "%~dp0"

set "PYTHON="

call :try "%~dp0.venv\Scripts\python.exe"
call :try "%~dp0venv\Scripts\python.exe"

if not defined PYTHON (
  for %%C in (python python3 py) do (
    if not defined PYTHON call :trycmd %%C
  )
)

if not defined PYTHON (
  for /d %%D in ("%LocalAppData%\Programs\Python\Python*") do (
    if not defined PYTHON call :try "%%D\python.exe"
  )
)

if not defined PYTHON (
  call :try "C:\Users\lyx33\.cache\codex-runtimes\codex-primary-runtime\dependencies\python\python.exe"
)

if not defined PYTHON (
  echo.
  echo Could not find Python.
  echo Please install Python for Windows first.
  echo.
  pause
  exit /b 1
)

echo Using Python: %PYTHON%
"%PYTHON%" -m PyInstaller --version >nul 2>nul
if errorlevel 1 (
  echo.
  echo PyInstaller is not installed. Installing now...
  "%PYTHON%" -m pip install pyinstaller
  if errorlevel 1 (
    echo.
    echo PyInstaller install failed. Please check your network, then run this file again.
    pause
    exit /b 1
  )
)

"%PYTHON%" -m PyInstaller --noconfirm "PMV录入软件.spec"
if errorlevel 1 (
  echo.
  echo Build failed.
  pause
  exit /b 1
)

echo.
echo Build complete:
echo   %~dp0dist\PMV多中心随访数据录入软件.exe
echo.
pause
exit /b

:try
if "%~1"=="" exit /b
if not exist "%~1" exit /b
"%~1" -c "import tkinter as tk; import openpyxl; root=tk.Tk(); root.destroy()" >nul 2>nul
if not errorlevel 1 set "PYTHON=%~1"
exit /b

:trycmd
where "%~1" >nul 2>nul
if errorlevel 1 exit /b
"%~1" -c "import tkinter as tk; import openpyxl; root=tk.Tk(); root.destroy()" >nul 2>nul
if not errorlevel 1 set "PYTHON=%~1"
exit /b
