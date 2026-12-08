@echo off
cd /d "%~dp0"
echo ==============================================
echo   마르디 입점검수 자동화 - 설치
echo ==============================================
echo.

set "PY="
where py >nul 2>nul
if not errorlevel 1 set "PY=py -3"
if defined PY goto HAVEPY
python --version >nul 2>nul
if not errorlevel 1 set "PY=python"
if defined PY goto HAVEPY

echo [1/2] 파이썬이 없어서 설치합니다. 창이 뜨면 "예"를 눌러 주세요...
winget install -e --id Python.Python.3.12 --accept-source-agreements --accept-package-agreements
echo.
echo ----------------------------------------------
echo  파이썬 설치가 끝났습니다.
echo  이 창을 닫고 "1_설치.bat" 을 한 번 더 실행해 주세요.
echo  (그래도 같은 메시지가 나오면 노트북을 재부팅 후 다시 실행)
echo ----------------------------------------------
pause
exit /b

:HAVEPY
echo [1/2] 파이썬 확인:
%PY% --version
echo.
echo [2/2] 필요한 부품 설치 중... (1~3분)
%PY% -m pip install --upgrade pip --quiet
%PY% -m pip install "pandas>=2.2,<4" "openpyxl>=3.1,<4" "xlrd>=2.0,<3" "playwright>=1.49,<2" "keyring>=25,<27" "cryptography>=42,<47" --quiet
if errorlevel 1 goto FAIL
%PY% -c "import pandas, openpyxl, xlrd, playwright, keyring, cryptography; print('  OK')"
if errorlevel 1 goto FAIL
echo.
echo ==============================================
echo  설치 완료!
echo  다음: config.ini 를 메모장으로 열어
echo        회사코드 / 아이디 / 그룹코드 / 매장코드 입력
echo        (비밀번호는 적지 마세요 - 처음 실행할 때 물어봅니다)
echo ==============================================
pause
exit /b

:FAIL
echo.
echo  설치 중 오류가 났습니다. 인터넷 연결을 확인하고 다시 실행해 주세요.
pause
exit /b
