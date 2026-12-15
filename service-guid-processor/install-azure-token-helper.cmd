@echo off
setlocal

set "SCRIPT_DIR=%~dp0"
set "INSTALLER=%SCRIPT_DIR%install-azure-token-helper.ps1"

if not exist "%INSTALLER%" (
    echo Could not find install-azure-token-helper.ps1.
    echo Extract all files from the helper ZIP, then run this file again.
    pause
    exit /b 1
)

echo Installing the Service GUID Azure Token Helper...
powershell.exe -NoLogo -NoProfile -ExecutionPolicy Bypass -File "%INSTALLER%"
set "INSTALL_EXIT_CODE=%ERRORLEVEL%"

if not "%INSTALL_EXIT_CODE%"=="0" (
    echo.
    echo Installation failed with exit code %INSTALL_EXIT_CODE%.
    pause
)

exit /b %INSTALL_EXIT_CODE%
