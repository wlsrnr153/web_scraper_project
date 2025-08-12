import os
import subprocess
import sys
import shutil
import tempfile

# 실행할 파이썬 파일 경로
target_file = r"C:\Users\wlsrn\OneDrive\바탕 화면\excel_format_apply_new.py"

# 엑셀 파일 경로 (바탕 화면에 있는 실제 파일로 변경)
original_excel_file = r"C:\Users\wlsrn\OneDrive\바탕 화면\불용내역-업체견적-3.28.xls.xlsx"

try:
    print(f"원본 파일 존재 여부: {os.path.exists(original_excel_file)}")
    
    if not os.path.exists(original_excel_file):
        print("엑셀 파일이 존재하지 않습니다. 파일 경로를 확인해주세요.")
    else:
        # 임시 디렉토리에 영어 경로로 파일 복사
        temp_dir = tempfile.mkdtemp()
        temp_excel_file = os.path.join(temp_dir, "excel_file.xlsx")
        
        print(f"파일을 영어 경로로 복사 중: {temp_excel_file}")
        try:
            shutil.copy2(original_excel_file, temp_excel_file)
            print(f"파일 복사 완료: {os.path.exists(temp_excel_file)}")
            
            # 파일을 하나씩 직접 입력하여 실행
            print(f"스크립트를 실행합니다...")
            script_command = f'python "{target_file}"'
            print(f"명령어: {script_command}")
            print(f"입력할 파일 경로: {temp_excel_file}")
            
            print("\n===== 프로그램 실행 결과 =====")
            proc = subprocess.Popen(script_command, shell=True, 
                                  stdin=subprocess.PIPE, 
                                  stdout=subprocess.PIPE, 
                                  stderr=subprocess.PIPE, 
                                  text=True)
            
            # 입력 제공
            stdout, stderr = proc.communicate(input=temp_excel_file)
            
            print("--- 표준 출력 ---")
            print(stdout)
            print("--- 표준 에러 ---")
            print(stderr)
            print(f"종료 코드: {proc.returncode}")
            
        except Exception as e:
            print(f"파일 복사 또는 실행 중 오류: {e}")
        finally:
            # 임시 파일 정리
            try:
                shutil.rmtree(temp_dir)
                print(f"임시 디렉토리 삭제: {temp_dir}")
            except:
                print(f"임시 디렉토리 삭제 실패: {temp_dir}")
    
except Exception as e:
    print(f"오류 발생: {e}") 