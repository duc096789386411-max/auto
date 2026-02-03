@echo off
setlocal EnableExtensions EnableDelayedExpansion

REM ==========================================================
REM  SETUP_FULLAUTO.bat
REM  Usage:
REM    SETUP_FULLAUTO.bat <EXTENSION_ID>
REM  Example:
REM    SETUP_FULLAUTO.bat pppfjobfbofhfgdjopffmkhpbnfoenjc
REM ==========================================================

if "%~1"=="" (
  echo [ERROR] Missing EXTENSION_ID.
  echo Example: %~nx0 pppfjobfbofhfgdjopffmkhpbnfoenjc
  exit /b 1
)

set "EXT_ID=%~1"
set "ROOT=%~dp0"
cd /d "%ROOT%"

set "APP_PY=%ROOT%app\app_notion_pro.py"
set "REQ=%ROOT%requirements.txt"
set "VENV_PY=%ROOT%.venv\Scripts\python.exe"

set "NH_DIR=%ROOT%native_host"
set "NH_MANIFEST=%NH_DIR%\native_host_manifest.json"
set "NH_RUNBAT=%NH_DIR%\run_native_host.bat"

set "LOGDIR=%ROOT%logs"
if not exist "%LOGDIR%" mkdir "%LOGDIR%"

echo ==========================================================
echo [1/7] Check folder structure + required files
echo ROOT: %ROOT%
echo APP : %APP_PY%
echo ==========================================================

if not exist "%APP_PY%" (
  echo [ERROR] Not found: %APP_PY%
  echo Put your app_notion_pro.py into: %ROOT%app\
  exit /b 1
)

if not exist "%NH_DIR%" (
  echo [ERROR] Not found folder: %NH_DIR%
  exit /b 1
)

if not exist "%NH_RUNBAT%" (
  echo [ERROR] Not found: %NH_RUNBAT%
  exit /b 1
)

if not exist "%NH_MANIFEST%" (
  echo [ERROR] Not found: %NH_MANIFEST%
  exit /b 1
)

echo ==========================================================
echo [2/7] Detect Python
echo ==========================================================

REM Prefer venv python if exists
if exist "%VENV_PY%" (
  set "PY=%VENV_PY%"
  goto :PY_OK
)

REM Fallback to py launcher
where py >nul 2>nul
if %errorlevel%==0 (
  set "PY=py -3"
  goto :PY_OK
)

REM Fallback to python in PATH
where python >nul 2>nul
if %errorlevel%==0 (
  set "PY=python"
  goto :PY_OK
)

echo [ERROR] Python not found.
echo Install Python and tick "Add to PATH", or install Python Launcher (py).
exit /b 1

:PY_OK
echo Using Python: %PY%

echo ==========================================================
echo [3/7] Create venv (if missing)
echo ==========================================================

if exist "%VENV_PY%" (
  echo Venv already exists: %VENV_PY%
) else (
  echo Creating venv .venv ...
  %PY% -m venv "%ROOT%.venv"
  if %errorlevel% neq 0 (
    echo [ERROR] Failed to create venv.
    exit /b 1
  )
)

REM After creating venv, switch PY to venv python
if exist "%VENV_PY%" (
  set "PY=%VENV_PY%"
)

echo ==========================================================
echo [4/7] Install requirements (if requirements.txt exists)
echo ==========================================================

if exist "%REQ%" (
  "%PY%" -m pip install --upgrade pip >nul 2>nul
  "%PY%" -m pip install -r "%REQ%"
  if %errorlevel% neq 0 (
    echo [ERROR] pip install failed. Check your internet and requirements.txt
    exit /b 1
  )
) else (
  echo requirements.txt not found, skipping pip install.
)

echo ==========================================================
echo [5/7] Patch native_host_manifest.json (path + allowed_origins)
echo ==========================================================

REM Build absolute path to run_native_host.bat (escape backslashes for JSON)
for %%I in ("%NH_RUNBAT%") do set "NH_RUNBAT_ABS=%%~fI"
set "NH_RUNBAT_JSON=%NH_RUNBAT_ABS:\=\\%"

REM Use Python to patch manifest (no PowerShell)
"%PY%" -c ^
"import json,sys; p=r'%NH_MANIFEST%'; j=json.load(open(p,'r',encoding='utf-8')); j['path']=r'%NH_RUNBAT_ABS%'; j['allowed_origins']=[f'chrome-extension://%EXT_ID%/']; json.dump(j,open(p,'w',encoding='utf-8'),ensure_ascii=False,indent=2); print('Patched:',p)"

if %errorlevel% neq 0 (
  echo [ERROR] Failed to patch manifest.
  exit /b 1
)

echo ==========================================================
echo [6/7] Register Native Host (Chrome) in Registry
echo ==========================================================

for %%I in ("%NH_MANIFEST%") do set "NH_MANIFEST_ABS=%%~fI"
reg add "HKEY_CURRENT_USER\Software\Google\Chrome\NativeMessagingHosts\com.bigseller.fullauto" ^
  /ve /t REG_SZ /d "%NH_MANIFEST_ABS%" /f

if %errorlevel% neq 0 (
  echo [ERROR] Registry add failed.
  exit /b 1
)

echo ==========================================================
echo [7/7] Kill any process listening on port 8501 (Streamlit)
echo ==========================================================

for /f "tokens=5" %%a in ('netstat -ano ^| findstr :8501 ^| findstr LISTENING') do (
  echo Killing PID %%a on port 8501 ...
  taskkill /F /PID %%a >nul 2>nul
)

echo ==========================================================
echo DONE.
echo - Restart Chrome completely (End Task all chrome.exe), then open again.
echo - Open BigSeller order list page, refresh once, then press the floating BS button.
echo ==========================================================

REM Optional quick test: uncomment the next line to run Streamlit manually
REM "%PY%" -m streamlit run "%APP_PY%" --server.port 8501

exit /b 0
