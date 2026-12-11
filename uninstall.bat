@echo off
title CopyAsPicture uninstall

set "DEST=%APPDATA%\Microsoft\Excel\XLSTART\CopyAsPicture.xlam"

if not exist "%DEST%" (
    echo  CopyAsPicture is not installed.
    pause
    exit /b 0
)

del /f /q "%DEST%"
if errorlevel 1 (
    echo  Could not delete the add-in. Close Excel and try again.
    pause
    exit /b 1
)

echo  Uninstalled. Close Excel and open it again.
echo.
pause
