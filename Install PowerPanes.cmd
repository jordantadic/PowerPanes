@echo off
rem Double-click to build the add-in and register it with PowerPoint for this user.
rem
rem THIS HAS TO BE RUN FROM AN ORDINARY SHELL -- yours. A sandboxed assistant session
rem can run the same script, see it succeed, and leave nothing behind on the real
rem machine: its writes to HKCU and to AppData\Local go into a private overlay that it
rem then reads straight back. Close PowerPoint first; it holds the add-in file open.
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -File "tools\install.ps1"
set RC=%ERRORLEVEL%
echo.
if %RC% NEQ 0 (
  echo Install FAILED with exit code %RC%.
  echo If it said PowerPoint is running, close it and run this again.
) else (
  echo Done. Start PowerPoint and look for the PowerPanes tab.
  echo The Format and Selection panes open by themselves on the right.
)
echo.
pause
