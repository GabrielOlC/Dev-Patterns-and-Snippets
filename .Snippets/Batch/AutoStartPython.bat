@echo off
rem -------------------------------------------------------------------------
rem  Source: FEBRACA Forms, local preview of the pages in /public
rem  Name: AutoStartPython
rem  Purpose: Serves a project's static folder on this computer with a
rem      double-click and opens the browser once it answers, so a preview
rem      takes no typing and no Node.js.
rem  Context: Previewed the FEBRACA Forms pages before a push; only the pages
rem      run here, not the gateway behind /api.
rem  Technique: A hidden PowerShell keeps asking for the page and opens
rem      the browser on the first answer, giving up after cBrowserWaitSeconds.
rem  Requirements:
rem      - Python 3.7+ on PATH, which ships http.server
rem
rem  Notes: A project changes only the settings below. The script moves to
rem      its own folder first, so a shortcut to it works from anywhere. It
rem      serves cServeFolder, never the project root, so files such as .env
rem      stay out of reach. Closing the window stops the server.
rem
rem  Version: 261126
rem -------------------------------------------------------------------------

setlocal

rem Settings
set "cServeFolder=public"
set "cPort=8080"
set "cBrowserWaitSeconds=180"
set "cURL=http://localhost:%cPort%/"

cd /d "%~dp0"
for %%v in ("%~dp0.") do set "vProjectName=%%~nxv"
title %vProjectName% - local preview (python)

python --version >nul 2>nul
if errorlevel 1 (
  echo Python was not found. Install Python 3 from https://www.python.org and try again.
  pause
  exit /b 1
)

if not exist "%cServeFolder%\" (
  echo The folder "%cServeFolder%" was not found next to this file. Set cServeFolder at the top of it.
  pause
  exit /b 2
)

rem Opens the browser as soon as the local server answers. Each check allows
rem 5 s, since localhost tries IPv6 first and a server on IPv4 only, such as
rem wrangler dev, answers about 2 s later.
start "" /min powershell -NoProfile -WindowStyle Hidden -Command "$cURL='%cURL%'; $vDeadline=(Get-Date).AddSeconds(%cBrowserWaitSeconds%); while((Get-Date) -lt $vDeadline){ try { Invoke-WebRequest $cURL -UseBasicParsing -TimeoutSec 5 | Out-Null; Start-Process $cURL; break } catch { Start-Sleep 1 } }"

echo Serving "%cServeFolder%" at %cURL% - close this window to stop it.
python -m http.server %cPort% --directory "%cServeFolder%"
pause

rem -------------
rem Usage Example
rem -------------
rem Copy this file to the root of a project whose pages sit in /public, then
rem double-click it, or a shortcut to it.
