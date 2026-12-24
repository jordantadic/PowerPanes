@echo off
rem Double-click this while an unwanted PowerPoint is on screen.
rem It names whatever started it. Nothing is changed.
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -File "who-launched-powerpoint.ps1"
echo.
pause
