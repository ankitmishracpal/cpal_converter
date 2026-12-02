@echo off
rem Double-click to convert the raw files in raw\ into standard CSVs in standard\.
setlocal
set "PY="
for /f "delims=" %%i in ('where python 2^>nul') do if not defined PY set "PY=%%i"
if not defined PY (
  echo Could not find Python. Install Python 3 and the openpyxl package.
  pause
  exit /b 1
)
"%PY%" "%~dp0convert.py" %*
echo.
pause
