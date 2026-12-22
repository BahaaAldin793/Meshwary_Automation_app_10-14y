@echo off
cd /d "%~dp0"
echo ==== Building Automation.exe ====
where node >nul 2>nul
if errorlevel 1 (
  echo Node.js is not installed. Install the LTS version from https://nodejs.org then run this file again.
  pause
  exit /b 1
)
call npm install
if errorlevel 1 (
  echo npm install failed. Check your internet connection and try again.
  pause
  exit /b 1
)
call npm run build
if errorlevel 1 (
  echo Build failed. See the messages above.
  pause
  exit /b 1
)
echo.
echo DONE: dist\Automation.exe
echo Copy Automation.exe + data.xlsx to the other computer.
explorer dist
pause
