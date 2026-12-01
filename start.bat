@echo off
chcp 65001 >nul
cd /d "%~dp0"
where node >nul 2>nul
if errorlevel 1 (
  echo Node.js wurde nicht gefunden.
  echo Bitte Node.js installieren: https://nodejs.org  ^(oder die portable ZIP-Version entpacken^)
  pause
  exit /b 1
)
set "OPEN_BROWSER=1"
node server.js
pause
