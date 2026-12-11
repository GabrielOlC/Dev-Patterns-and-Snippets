@echo off
rem -------------------------------------------------------------------------
rem  Source: Python generators and Geocoding-GoogleMaps-ThroughURL
rem  Name: AutoStartPythonScript
rem  Purpose: Runs a project's Python script with a double-click, inside its
rem      own .venv, creating that environment and installing its packages on
rem      the first run through uv, so a person needs nothing installed: uv
rem      installs itself, and Python too when none is found.
rem  Context: Launched one-off scripts (a generator, a geocoding run) for
rem      people who don't use a terminal.
rem  Technique: uv creates the .venv and installs requirements.txt; the
rem      .venv's own python.exe is then called directly, so nothing is
rem      activated and Python never needs to be on PATH. Files dropped on
rem      this .bat reach the script as its arguments, then the fixed ones
rem      in cScriptArgs, then any typed in the prompt.
rem  Requirements:
rem      - uv 0.11+ (https://docs.astral.sh/uv); when missing, the official
rem        installer runs once and the person opens this file again, so the
rem        new PATH is read and uv is never called by a path that may change
rem
rem  Notes: A project changes only the settings below. The script moves to
rem      its own folder first, so a shortcut to it works from anywhere. With
rem      cPythonVersion empty, any Python already installed is used, and uv
rem      downloads the latest only when none is found. A failed setup deletes
rem      the incomplete .venv, so the next run starts clean. uv keeps its
rem      download cache on the same drive as this file (cCacheFolder), since
rem      Windows can only hardlink packages into the .venv within one drive;
rem      on another drive they are copied instead. uv uses the
rem      Windows certificate store (UV_SYSTEM_CERTS), which keeps it working
rem      behind antivirus or proxy HTTPS inspection. The .venv has no pip:
rem      packages are added through requirements.txt, not python -m pip.
rem
rem  Version: 261211
rem -------------------------------------------------------------------------

setlocal

rem Settings
set "cScript=main.py"
rem Python the .venv uses: empty = any installed (newest downloaded if none); 3.12 = that version only; >=3.11 = a minimum
set "cPythonVersion="
rem Run after the packages on the first run, with the .venv's python, e.g. -m playwright install chromium
set "cPostInstall="
rem Arguments always passed to the script, after any dropped file; inner quotes are fine, e.g. --sheet "My Sheet" --column Address
set "cScriptArgs="
rem 1 = run right away; 0 = ask for extra arguments first (e.g. --help)
set "cSkipArgsPrompt=1"
rem 1 = keep the window open when the script ends without an error
set "cNeedsPauseAtEnd=0"
rem Where uv keeps downloaded packages: a folder on the drive this file is on, so they link instead of copying; any path; empty = uv's own default
set "cCacheFolder=%~d0\uv-cache"
set "cVenvFolder=.venv"
set "cRequirements=requirements.txt"

cd /d "%~dp0"
set "vPython=%cVenvFolder%\Scripts\python.exe"
set "UV_SYSTEM_CERTS=true"
if defined cCacheFolder set "UV_CACHE_DIR=%cCacheFolder%"

if not exist "%cScript%" (
  echo %cScript% was not found in "%CD%". Set cScript at the top of this file.
  pause
  exit /b 2
)

if not exist "%vPython%" (
  uv --version >nul 2>nul || goto :NoUv
  echo First run: creating %cVenvFolder%...
  if exist "%cVenvFolder%" rmdir /s /q "%cVenvFolder%"
  if defined cPythonVersion (
    uv venv "%cVenvFolder%" --python "%cPythonVersion%" || goto :SetupFailed
  ) else (
    uv venv "%cVenvFolder%" || goto :SetupFailed
  )
  if exist "%cRequirements%" (
    uv pip install --python "%vPython%" -r "%cRequirements%" || goto :SetupFailed
  )
  if defined cPostInstall (
    "%vPython%" %cPostInstall% || goto :SetupFailed
  )
  echo Environment ready.
  echo.
)

set "vArgs="
if not "%cSkipArgsPrompt%"=="1" (
  echo Type extra arguments, or press Enter to run as is:
  set /p "vArgs=python %cScript% %* %cScriptArgs% "
)

"%vPython%" "%cScript%" %* %cScriptArgs% %vArgs%
if errorlevel 1 (
  echo.
  echo %cScript% finished with exit code %errorlevel%.
  pause
  exit /b 1
)
if "%cNeedsPauseAtEnd%"=="1" pause
exit /b 0

:NoUv
echo uv was not found. Installing it once from https://astral.sh/uv ...
powershell -NoProfile -ExecutionPolicy Bypass -Command "irm https://astral.sh/uv/install.ps1 | iex"
if errorlevel 1 (
  echo.
  echo uv could not be installed. Check the internet connection, or install it from https://docs.astral.sh/uv, and try again.
  pause
  exit /b 1
)
echo.
echo uv is installed. Close this window and open this file again to continue.
pause
exit /b 0

:SetupFailed
echo.
echo Setup failed. Removing the incomplete %cVenvFolder% so the next run starts clean.
if exist "%cVenvFolder%" rmdir /s /q "%cVenvFolder%"
pause
exit /b 1

rem -------------
rem Usage Example
rem -------------
rem Copy this file next to the project's script and requirements.txt, set
rem cScript=wf_generate.py and cPythonVersion=3.12, then double-click it, or
rem drop a file on it to pass that file to the script.
