@echo off
setlocal

pushd "%~dp0" >nul 2>&1
if errorlevel 1 (
  echo [INFO] Could not enter the app folder.
  echo [INFO] UNC paths should be mapped automatically, but that failed.
  echo [INFO] Try copying the tool to a local folder and run it again.
  pause
  exit /b 1
)

if not exist ".venv\Scripts\python.exe" (
  echo [INFO] Python virtual environment was not found.
  echo [INFO] Run these commands first:
  echo   python -m venv .venv
  echo   .venv\Scripts\python -m pip install -r requirements.txt
  popd
  pause
  exit /b 1
)

".venv\Scripts\python.exe" ".\main.py"
set "EXIT_CODE=%ERRORLEVEL%"

popd
exit /b %EXIT_CODE%
