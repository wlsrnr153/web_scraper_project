@echo off
chcp 65001 > nul
title 엑셀 시트 분리 및 서식 적용 프로그램

echo ===== 엑셀 시트 분리 및 서식 적용 프로그램 =====
echo.

rem 현재 디렉토리 가져오기
set SCRIPT_DIR=%~dp0

rem 파이썬 스크립트 경로
set PYTHON_SCRIPT=%SCRIPT_DIR%excel_sheet_splitter.py

rem 파이썬 실행
python "%PYTHON_SCRIPT%"

echo.
echo 프로그램이 종료되었습니다. 아무 키나 누르면 창이 닫힙니다...
pause > nul 