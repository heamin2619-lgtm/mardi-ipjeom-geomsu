@echo off
cd /d "%~dp0"
echo ==============================================
echo   이 노트북에 저장된 good-md 비밀번호 삭제
echo   (노트북을 반납하거나 다른 사람에게 넘길 때)
echo ==============================================
set "PY="
where py >nul 2>nul
if not errorlevel 1 set "PY=py -3"
if not defined PY set "PY=python"
%PY% -W ignore check.py --forget-password
if exist "browser_profile" rmdir /s /q "browser_profile"
echo 브라우저 기록(browser_profile)도 삭제했습니다.
echo.
pause
