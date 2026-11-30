@echo off
setlocal
where node.exe >nul 2>&1
if errorlevel 1 (
  echo Node.js 22 or newer is required. Install it, then run this script again.
  set "result=1"
  goto done
)
node -e "process.exit(Number(process.versions.node.split('.')[0]) >= 22 ? 0 : 1)"
if errorlevel 1 (
  echo Node.js 22 or newer is required.
  set "result=1"
  goto done
)
if "%~1"=="" (
  node "%~dp0install.mjs"
) else (
  node "%~dp0install.mjs" "%~1"
)
set "result=%errorlevel%"
if not "%result%"=="0" echo Installation failed. Check the R7 Office installation path.
if "%result%"=="0" echo Open a new file in R7 Office to load the plug-in.
:done
if not defined R7_RELEASE_NO_PAUSE pause
exit /b %result%
