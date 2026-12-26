@echo off
setlocal EnableExtensions
cd /d "%~dp0"

echo ================================================
echo DOCX Signature App - one-click launcher
echo ================================================

where node >nul 2>&1
if errorlevel 1 goto install_node

goto check_node_version

:check_node_version
set "NODE_MAJOR="
for /f "delims=" %%V in ('node -p "Number(process.versions.node.split('.')[0])" 2^>nul') do set "NODE_MAJOR=%%V"
if not defined NODE_MAJOR goto install_node
if %NODE_MAJOR% LSS 20 goto old_node

where npm >nul 2>&1
if errorlevel 1 goto no_npm

if not exist "node_modules\vite\bin\vite.js" goto install_dependencies
goto start_app

:install_dependencies
echo First run: installing app packages. This can take a few minutes...
call npm install --no-audit --no-fund
if errorlevel 1 goto install_failed

goto start_app

:start_app
choice /C YN /M "Check and unblock downloaded Office files before launch?"
if errorlevel 2 goto launch_app
powershell.exe -NoLogo -NoProfile -ExecutionPolicy Bypass -STA -File "%~dp0Check-UnblockOfficeFiles.ps1"
if errorlevel 1 echo Preflight had a problem; continuing without changes.

:launch_app
echo Starting the local app and opening your browser...
echo Keep this window open while using the app.
call npm run dev:local -- --open
set "APP_EXIT_CODE=%ERRORLEVEL%"
if not "%APP_EXIT_CODE%"=="0" (
  echo.
  echo The app stopped with an error. Check the messages above.
  pause
)
exit /b %APP_EXIT_CODE%

:install_node
where winget >nul 2>&1
if errorlevel 1 goto manual_node
echo Node.js 20 or newer is needed. It is not currently available.
choice /C YN /M "Install Node.js LTS now with winget?"
if errorlevel 2 goto manual_node
winget install --id OpenJS.NodeJS.LTS --exact --accept-source-agreements --accept-package-agreements
if errorlevel 1 goto manual_node
set "PATH=%ProgramFiles%\nodejs;%LocalAppData%\Programs\nodejs;%PATH%"
where node >nul 2>&1
if errorlevel 1 goto restart_after_node_install
goto check_node_version

:old_node
echo This app needs Node.js 20 or newer. Current version:
node --version
goto manual_node

:no_npm
echo npm was not found. Please repair or reinstall Node.js 20 or newer.
goto manual_node

:restart_after_node_install
echo Node.js was installed, but Windows has not updated this window's PATH.
echo Close this window, then double-click Start.bat again.
pause
exit /b 1

:manual_node
echo.
echo Install Node.js 20 or newer, then double-click Start.bat again.
echo Download page: https://nodejs.org/en/download/
start "" "https://nodejs.org/en/download/"
pause
exit /b 1

:install_failed
echo.
echo Could not install app packages. Check your internet connection and try again.
pause
exit /b 1
