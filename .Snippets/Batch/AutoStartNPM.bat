@echo off
rem -------------------------------------------------------------------------
rem  Source: FEBRACA site, local preview before a push
rem  Name: AutoStartNPM
rem  Purpose: Starts a Node project's dev script on this computer with a
rem      double-click and opens the browser once the server answers, so a
rem      preview takes no typing.
rem  Context: Previewed the FEBRACA site before a push: its cf:dev script
rem      builds the site and starts the same Worker that runs on Cloudflare
rem      (pages + /api).
rem  Technique: A hidden PowerShell keeps asking for the page and opens
rem      the browser on the first answer, so a slow build never opens on an
rem      error page; it gives up after cBrowserWaitSeconds.
rem  Requirements:
rem      - Node.js, with npm on PATH
rem        (when missing, the script offers to install the LTS through winget)
rem      - A package.json whose scripts include cNpmScript
rem
rem  Notes: A project changes only the settings below. The script moves to
rem      its own folder first, so a shortcut to it works from anywhere. The
rem      first run installs the dependencies, while node_modules is missing.
rem      Closing the window stops the server.
rem
rem  Version: 261126
rem -------------------------------------------------------------------------

setlocal

rem Settings: cPort is the port cNpmScript listens on.
set "cNpmScript=cf:dev"
set "cPort=8789"
set "cBrowserWaitSeconds=180"
set "cURL=http://localhost:%cPort%/"

cd /d "%~dp0"
for %%v in ("%~dp0.") do set "vProjectName=%%~nxv"
title %vProjectName% - local preview (npm)

where npm >nul 2>nul
if errorlevel 1 (
  echo Node.js was not found. It installs with: winget install -e --id OpenJS.NodeJS.LTS
  choice /m "Install it now"
  if not errorlevel 2 (
    winget install -e --id OpenJS.NodeJS.LTS --source winget --accept-package-agreements --accept-source-agreements
    echo Close this window and open this file again, so it finds Node.js.
    pause
  )
  exit /b 1
)

if not exist package.json (
  echo No package.json was found next to this file. Copy it to the project root.
  pause
  exit /b 2
)

if not exist node_modules (
  echo Installing dependencies, first run only...
  call npm install
  if errorlevel 1 ( pause & exit /b 1 )
)

rem Opens the browser as soon as the local server answers. Each check allows
rem 5 s, since localhost tries IPv6 first and a server on IPv4 only, such as
rem wrangler dev, answers about 2 s later.
start "" /min powershell -NoProfile -WindowStyle Hidden -Command "$cURL='%cURL%'; $vDeadline=(Get-Date).AddSeconds(%cBrowserWaitSeconds%); while((Get-Date) -lt $vDeadline){ try { Invoke-WebRequest $cURL -UseBasicParsing -TimeoutSec 5 | Out-Null; Start-Process $cURL; break } catch { Start-Sleep 1 } }"

echo Starting "npm run %cNpmScript%" at %cURL% - close this window to stop it.
call npm run %cNpmScript%
pause

rem -------------
rem Usage Example
rem -------------
rem Copy this file to the project root, next to package.json, set cNpmScript
rem and cPort to the project's dev script and its port, then double-click it,
rem or a shortcut to it.
