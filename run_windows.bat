@echo off
chcp 65001 >nul
cd /d "%~dp0"
if not exist .venv (
  py -3 -m venv .venv
)
call .venv\Scripts\activate
python -m pip install --upgrade pip
pip install -r requirements.txt
if not exist .env (
  copy .env.example .env
  echo.
  echo Заполните BOT_TOKEN в файле .env и запустите run_windows.bat еще раз.
  notepad .env
  pause
  exit /b
)
python bot.py
pause
