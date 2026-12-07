@echo off
rem Builds the Windows installer and portable .exe for this PC's processor (x64 or ARM64).
rem Needs Node.js 22 or later (https://nodejs.org). Output: release\
cd /d "%~dp0"
call npm ci --no-audit --no-fund || exit /b 1
call npm test || exit /b 1
if /i "%PROCESSOR_ARCHITECTURE%"=="ARM64" (call npm run dist:win:arm64) else (call npm run dist:win:x64)
echo.
echo Done. The installer and portable version are in %CD%\release
