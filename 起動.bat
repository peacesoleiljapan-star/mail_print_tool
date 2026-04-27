@echo off
cd /d %~dp0
if not exist .venv\Scripts\python.exe (
  echo [INFO] Python仮想環境が見つかりません。
  echo [INFO] 先に以下を実行してください:
  echo   python -m venv .venv
  echo   .venv\Scripts\python -m pip install -r requirements.txt
  pause
  exit /b 1
)
.venv\Scripts\python main.py
