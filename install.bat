@echo off
title CopyAsPicture install

echo.
echo  Installing CopyAsPicture...
echo.

set "DEST=%APPDATA%\Microsoft\Excel\XLSTART"
if not exist "%DEST%" mkdir "%DEST%"

copy /y "%~dp0CopyAsPicture.xlam" "%DEST%\CopyAsPicture.xlam" >nul
if errorlevel 1 goto FAIL

powershell -NoProfile -Command "Unblock-File -LiteralPath '%DEST%\CopyAsPicture.xlam' -ErrorAction SilentlyContinue" >nul 2>&1

echo  Done.
echo.
echo  Close every Excel window, then open Excel again.
echo  Select cells and press Ctrl+Shift+C. Paste with Ctrl+V.
echo.
pause
exit /b 0

:FAIL
echo  Install failed. Could not write to:
echo      %DEST%
echo  Close Excel and try again.
echo.
pause
exit /b 1
