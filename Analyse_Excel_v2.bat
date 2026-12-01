@echo off
setlocal EnableExtensions
cd /d "%~dp0"

title Analyse des fichiers Excel

powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0Analyse_Excel_v2.ps1"

set "RC=%ERRORLEVEL%"
echo.
if not "%RC%"=="0" (
    echo Le programme s'est termine avec le code %RC%.
)
pause
exit /b %RC%
