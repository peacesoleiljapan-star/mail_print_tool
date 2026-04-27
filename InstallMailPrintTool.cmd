@echo off
setlocal EnableExtensions EnableDelayedExpansion

set "SOURCE_DIR=%~dp0"
if "%SOURCE_DIR:~-1%"=="\" set "SOURCE_DIR=%SOURCE_DIR:~0,-1%"

if defined MAIL_PRINT_TOOL_INSTALL_DIR (
    set "INSTALL_DIR=%MAIL_PRINT_TOOL_INSTALL_DIR%"
) else (
    set "INSTALL_DIR=%LOCALAPPDATA%\Programs\MailPrintTool"
)

set "APP_EXE=MailPrintTool.exe"
set "APP_PATH=%INSTALL_DIR%\%APP_EXE%"
set "DESKTOP_LAUNCHER=%USERPROFILE%\Desktop\Mail Print Tool.lnk"
set "START_MENU_DIR=%APPDATA%\Microsoft\Windows\Start Menu\Programs"
set "START_MENU_LAUNCHER=%START_MENU_DIR%\Mail Print Tool.lnk"
set "LEGACY_DESKTOP_LAUNCHER=%USERPROFILE%\Desktop\Mail Print Tool.cmd"
set "LEGACY_START_MENU_LAUNCHER=%START_MENU_DIR%\Mail Print Tool.cmd"

echo Installing Mail Print Tool...
echo.

for %%I in ("%APP_EXE%" "_internal" "README_USER.txt") do (
    if not exist "%SOURCE_DIR%\%%~I" (
        echo Required file or folder was not found: %%~I
        goto :fail
    )
)

if /I not "%SOURCE_DIR%"=="%INSTALL_DIR%" (
    if not exist "%INSTALL_DIR%" mkdir "%INSTALL_DIR%"

    robocopy "%SOURCE_DIR%" "%INSTALL_DIR%" /MIR /R:1 /W:1 /XJ /NFL /NDL /NJH /NJS /NP >nul
    set "ROBOCOPY_EXIT=!ERRORLEVEL!"
    if !ROBOCOPY_EXIT! GEQ 8 (
        echo Copy failed. Robocopy exit code: !ROBOCOPY_EXIT!
        goto :fail
    )
)

if not exist "%START_MENU_DIR%" mkdir "%START_MENU_DIR%"

call :write_launcher "%DESKTOP_LAUNCHER%"
if errorlevel 1 goto :fail
call :write_launcher "%START_MENU_LAUNCHER%"
if errorlevel 1 goto :fail

if exist "%LEGACY_DESKTOP_LAUNCHER%" del /f /q "%LEGACY_DESKTOP_LAUNCHER%" >nul 2>&1
if exist "%LEGACY_START_MENU_LAUNCHER%" del /f /q "%LEGACY_START_MENU_LAUNCHER%" >nul 2>&1

echo Setup completed.
echo.
echo Install location:
echo   %INSTALL_DIR%
echo.
echo The app will start automatically now.
echo Next time, use the desktop shortcut named "Mail Print Tool".

if "%MAIL_PRINT_TOOL_OPEN_README%"=="1" if exist "%INSTALL_DIR%\README_USER.txt" (
    start "" notepad.exe "%INSTALL_DIR%\README_USER.txt"
)

if not "%MAIL_PRINT_TOOL_SKIP_LAUNCH%"=="1" (
    start "" "%APP_PATH%"
)

echo.
if "%MAIL_PRINT_TOOL_NO_PAUSE%"=="1" exit /b 0
pause
exit /b 0

:write_launcher
set "LAUNCHER_PATH=%~1"
set "MAIL_PRINT_TOOL_SHORTCUT_PATH=%LAUNCHER_PATH%"
set "MAIL_PRINT_TOOL_SHORTCUT_TARGET=%APP_PATH%"
set "MAIL_PRINT_TOOL_SHORTCUT_WORKDIR=%INSTALL_DIR%"
set "MAIL_PRINT_TOOL_SHORTCUT_ICON=%APP_PATH%,0"

powershell -NoProfile -ExecutionPolicy Bypass -Command "$shell = New-Object -ComObject WScript.Shell; $shortcut = $shell.CreateShortcut($env:MAIL_PRINT_TOOL_SHORTCUT_PATH); $shortcut.TargetPath = $env:MAIL_PRINT_TOOL_SHORTCUT_TARGET; $shortcut.WorkingDirectory = $env:MAIL_PRINT_TOOL_SHORTCUT_WORKDIR; $shortcut.IconLocation = $env:MAIL_PRINT_TOOL_SHORTCUT_ICON; $shortcut.Description = 'Mail Print Tool'; $shortcut.Save()" >nul
if errorlevel 1 exit /b 1
exit /b 0

:fail
echo.
echo Installation failed.
if "%MAIL_PRINT_TOOL_NO_PAUSE%"=="1" exit /b 1
pause
exit /b 1
