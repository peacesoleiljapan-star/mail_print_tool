@echo off
setlocal
powershell -ExecutionPolicy Bypass -File "%~dp0build_package.ps1"
if errorlevel 1 pause
endlocal
