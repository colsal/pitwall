@echo off
rem ===========================================================================
rem  Pitwall Setup (developers) - build from source and install on this PC.
rem  %~dp0 is THIS file's folder, so it works no matter where you run it from
rem  (Explorer double-click, CMD, or a Desktop shortcut). Any args pass through,
rem  e.g.  Install-Pitwall.cmd -Uninstall   or   Install-Pitwall.cmd -NoBuild
rem  End users never need this: the Pitwall icon sets itself up.
rem ===========================================================================
setlocal
title Pitwall Setup

echo ===========================================================
echo   Pitwall race bridge - install / update
echo ===========================================================
echo.

powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0Install-Pitwall.ps1" %*
set RC=%ERRORLEVEL%

echo.
if not "%RC%"=="0" (
  echo Setup hit a problem - read the messages above.
) else (
  echo Setup finished. Double-click "Pitwall" on the Desktop.
)
echo.
pause
endlocal
