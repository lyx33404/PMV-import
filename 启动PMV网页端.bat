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
  echo Could not find a Python runtime with openpyxl.
  echo Please install Python for Windows and run:
  echo   python -m pip install openpyxl
  echo.
  pause
  exit /b 1
)

echo Using Python: %PYTHON%
echo.
"%PYTHON%" "%~dp0pmv_web_app.py" --host 0.0.0.0 --port 8000
pause
exit /b

:try
if "%~1"=="" exit /b
if not exist "%~1" exit /b
"%~1" -c "import openpyxl" >nul 2>nul
if not errorlevel 1 set "PYTHON=%~1"
exit /b

:trycmd
where "%~1" >nul 2>nul
if errorlevel 1 exit /b
"%~1" -c "import openpyxl" >nul 2>nul
if not errorlevel 1 set "PYTHON=%~1"
exit /b
