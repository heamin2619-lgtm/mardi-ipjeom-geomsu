@echo off
cd /d "%~dp0"
set "PY="
where py >nul 2>nul
if not errorlevel 1 set "PY=py -3"
if not defined PY set "PY=python"
%PY% -W ignore update.py
%PY% -W ignore check.py %*
echo.
pause
