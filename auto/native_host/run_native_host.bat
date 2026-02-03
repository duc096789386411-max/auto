@echo off
setlocal
cd /d %~dp0

set "ROOT=%~dp0.."
set "PY=%ROOT%\.venv\Scripts\python.exe"

if exist "%PY%" (
  "%PY%" "%~dp0native_host.py"
  exit /b %errorlevel%
)

where py >nul 2>nul
if %errorlevel%==0 (
  py -3 "%~dp0native_host.py"
  exit /b %errorlevel%
)

python "%~dp0native_host.py"
exit /b %errorlevel%
