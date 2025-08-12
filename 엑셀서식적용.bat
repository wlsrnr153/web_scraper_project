@echo off
chcp 65001 > nul
title 엑셀 서식 적용 프로그램 실행

echo ===== 엑셀 서식 적용 프로그램 시작 =====
echo.

python excel_formatter.py

echo.
echo 프로그램이 종료되었습니다.
pause > nul 