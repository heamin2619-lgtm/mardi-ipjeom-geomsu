@echo off
cd /d "%~dp0"
echo ==============================================
echo   [담당자 전용] 수정한 버전을 매장에 배포
echo ==============================================
echo  - 수정한 파일을 서명하고 GitHub 에 올립니다.
echo  - 매장 노트북은 다음 실행 때 자동으로 새 버전을 씁니다.
echo.
py -3 -W ignore tools\publish_update.py
echo.
pause
