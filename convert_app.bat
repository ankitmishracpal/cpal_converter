@echo off
rem Double-click to open the CPAL data converter window.
setlocal
set "PY="
for /f "delims=" %%i in ('where pythonw 2^>nul') do if not defined PY set "PY=%%i"
if defined PY (
  start "" "%PY%" "%~dp0convert_app.py"
  exit /b 0
)
for /f "delims=" %%i in ('where python 2^>nul') do if not defined PY set "PY=%%i"
if not defined PY (
  echo Could not find Python. Install Python 3 and the openpyxl package.
  pause
  exit /b 1
)
"%PY%" "%~dp0convert_app.py"
