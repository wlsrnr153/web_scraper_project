@echo off
echo ===== EXE 파일 빌드 시작 =====

rem PyInstaller를 사용하여 GUI 버전 빌드
pyinstaller --noconfirm --onefile --windowed --name "엑셀시트분리" excel_sheet_splitter_gui.py

echo 빌드 완료! dist 폴더에서 "엑셀시트분리.exe" 파일을 찾을 수 있습니다.
pause 