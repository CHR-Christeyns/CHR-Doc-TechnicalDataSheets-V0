@echo off
setlocal enabledelayedexpansion

REM Full path of this BAT file
set BAT_DIR=%~dp0

REM Default values (DEV)
set MODE=DEV
set PORT=3104

REM Detect PROD path
echo %BAT_DIR% | find /I "Python Scripts\MASTER DATA" >nul
if not errorlevel 1 (
    set MODE=PROD
    set PORT=3102
)

REM App directory (adjust only if needed)
cd /d C:\..\MASTER_DATA\CHR-MARKETING-PROJECTS\TDS-MANAMENT-PORTAL

echo =====================================
echo Mode : %MODE%
echo Port : %PORT%
echo Path : %BAT_DIR%
echo =====================================

waitress-serve --host=0.0.0.0 --port=%PORT% app:app
pause