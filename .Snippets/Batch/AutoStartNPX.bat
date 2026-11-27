@echo off
rem -------------------------------------------------------------------------
rem  Source: Dev-Patterns-and-Snippets, next to AutoStartPython and AutoStartNPM
rem  Name: AutoStartNPX
rem  Purpose: Starts a Cloudflare Worker on this computer with a double-click,
rem      pages and /api as in production, and opens the browser once it
rem      answers, with nothing installed in the project.
rem  Context: Written as the npx launcher of the toolkit, for Cloudflare
rem      projects with no build step and no npm dependencies.
rem  Technique: npx runs cNpxPackage from its cache, downloading it on the
rem      first run only; the package is pinned to a major version, so an
rem      update never changes it unannounced. A hidden PowerShell keeps asking for
rem      the page and opens the browser on the first answer, giving
rem      up after cBrowserWaitSeconds.
rem  Requirements:
rem      - Node.js 22.12+, with npx on PATH
rem        (when missing, the script offers to install the LTS through winget)
rem      - A wrangler.jsonc, wrangler.json or wrangler.toml next to this file
rem      - Wrangler 4, which npx fetches by itself
rem
rem  Notes: A project changes only the settings below. The script moves to
rem      its own folder first, so a shortcut to it works from anywhere. With
rem      --port, wrangler fails when cPort is taken instead of moving to
rem      another port, which the browser would never find. Local secrets come
rem      from .dev.vars, as in any wrangler dev. A project with a build step
rem      or npm dependencies uses AutoStartNPM instead. Closing the window
rem      stops the server.
rem
rem  Version: 261126
rem -------------------------------------------------------------------------

setlocal

rem Settings
set "cPort=8787"
set "cBrowserWaitSeconds=180"
set "cURL=http://localhost:%cPort%/"
set "cNpxPackage=wrangler@4"

cd /d "%~dp0"
for %%v in ("%~dp0.") do set "vProjectName=%%~nxv"
title %vProjectName% - local preview (npx)

where npx >nul 2>nul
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

if not exist wrangler.jsonc if not exist wrangler.json if not exist wrangler.toml (
  echo No wrangler.jsonc, wrangler.json or wrangler.toml was found next to this file.
  pause
  exit /b 2
)

rem Opens the browser as soon as the local server answers. Each check allows
rem 5 s, since localhost tries IPv6 first and a server on IPv4 only, such as
rem wrangler dev, answers about 2 s later.
start "" /min powershell -NoProfile -WindowStyle Hidden -Command "$cURL='%cURL%'; $vDeadline=(Get-Date).AddSeconds(%cBrowserWaitSeconds%); while((Get-Date) -lt $vDeadline){ try { Invoke-WebRequest $cURL -UseBasicParsing -TimeoutSec 5 | Out-Null; Start-Process $cURL; break } catch { Start-Sleep 1 } }"

echo Starting the Worker at %cURL% through %cNpxPackage% - close this window to stop it.
call npx --yes %cNpxPackage% dev --port %cPort%
pause

rem -------------
rem Usage Example
rem -------------
rem Copy this file to the root of a Cloudflare project, next to its wrangler
rem config, then double-click it, or a shortcut to it. The first run takes
rem longer, while npx downloads Wrangler.
