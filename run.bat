@echo off
setlocal
cd /d "%~dp0"
if not exist .venv (
  echo Virtual env not found. Run install.bat first.
  pause
  exit /b 1
)
call .venv\Scripts\activate
rem Bind to localhost only and turn off Streamlit usage stats.
streamlit run app.py --server.address 127.0.0.1 --server.port 8501 --server.maxUploadSize 100 --browser.gatherUsageStats false
