@echo off
setlocal
cd /d "%~dp0"

call .venv\Scripts\activate
streamlit run app\app_notion_pro.py --server.port 8501 --server.address 127.0.0.1

pause
