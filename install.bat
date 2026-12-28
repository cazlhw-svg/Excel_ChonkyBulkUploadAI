@echo off
setlocal
cd /d "%~dp0"
if not exist .venv (
  py -3 -m venv .venv || python -m venv .venv
)
call .venv\Scripts\activate
python -m pip install --upgrade pip
pip install -r requirements.txt
if not exist .env (
  copy .env.example .env
  echo Created .env from .env.example. Edit it to set your local AI provider/model.
)
echo.
echo Install complete. Run run.bat to start.
pause
