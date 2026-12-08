@echo off
cd /d "%~dp0"
echo ==============================================
echo   good-md 비밀번호 다시 입력
echo   (good-md 비밀번호를 바꿨을 때만 실행하세요)
echo ==============================================
set "PY="
where py >nul 2>nul
if not errorlevel 1 set "PY=py -3"
if not defined PY set "PY=python"
%PY% -W ignore check.py --reset-password
echo.
pause
