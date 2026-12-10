@echo off
setlocal EnableExtensions DisableDelayedExpansion
set "INPUT=%~f1"
if not defined INPUT set "INPUT=%~dp0Matris.xlsx"
set "SCRIPT=%~dp0weekly_matrix.py"
set "ENV_PY=%LOCALAPPDATA%\WeeklyMatrix\venv\Scripts\python.exe"
if not exist "%SCRIPT%" (
  echo Missing weekly_matrix.py next to this launcher.
  goto fail
)
if not exist "%INPUT%" (
  echo Excel file not found: "%INPUT%"
  goto fail
)
if exist "%ENV_PY%" goto deps
py -3 -V >nul 2>&1
if errorlevel 1 goto try_python
py -3 -m venv "%LOCALAPPDATA%\WeeklyMatrix\venv"
if errorlevel 1 goto fail
goto deps
:try_python
python -V >nul 2>&1
if errorlevel 1 (
  echo Install Python 3 from python.org and enable Add Python to PATH.
  goto fail
)
python -m venv "%LOCALAPPDATA%\WeeklyMatrix\venv"
if errorlevel 1 goto fail
:deps
"%ENV_PY%" -m pip install -r "%~dp0requirements.txt"
if errorlevel 1 goto fail
:run
"%ENV_PY%" "%SCRIPT%" "%INPUT%"
if errorlevel 1 goto fail
echo Report saved next to the selected workbook.
pause
exit /b 0
:fail
echo Could not create the report. See the message above.
pause
exit /b 1
