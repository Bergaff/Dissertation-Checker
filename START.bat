@echo off
chcp 65001 >nul
setlocal
cd /d "%~dp0"
set "PYTHONUTF8=1"
set "PYTHONIOENCODING=utf-8"
where py >nul 2>&1
if not errorlevel 1 (
  py -3 -c "import tkinter" >nul 2>&1
  if not errorlevel 1 (
    py -3 "%~dp0auditor.py"
    goto finish
  )
)
where python >nul 2>&1
if not errorlevel 1 (
  python -c "import tkinter" >nul 2>&1
  if not errorlevel 1 (
    python "%~dp0auditor.py"
    goto finish
  )
)
for /d %%D in ("%LocalAppData%\Programs\Python\Python3*" "%ProgramFiles%\Python3*") do (
  if exist "%%~D\python.exe" (
    "%%~D\python.exe" -c "import tkinter" >nul 2>&1
    if not errorlevel 1 (
      "%%~D\python.exe" "%~dp0auditor.py"
      goto finish
    )
  )
)
echo Python 3 with tkinter not found. Install Python from python.org and enable Add Python to PATH.
pause
exit /b 1
:finish
if errorlevel 1 pause
