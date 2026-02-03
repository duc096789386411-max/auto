@echo off
setlocal
cd /d "%~dp0"

where python >nul 2>&1
if errorlevel 1 (
  echo Khong tim thay "python" trong PATH.
  echo Hay cai Python 3.11/3.12 (tick Add to PATH) hoac cai py launcher.
  pause
  exit /b 1
)

python -m venv .venv
if errorlevel 1 (
  echo Tao venv that bai.
  pause
  exit /b 1
)

call .venv\Scripts\activate
python -m pip install --upgrade pip wheel setuptools
pip install streamlit requests pandas openpyxl pillow

echo DONE
pause
