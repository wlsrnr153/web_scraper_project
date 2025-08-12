import os
import subprocess
import sys

# 실행할 파이썬 파일 경로
target_file = r"C:\Users\wlsrn\OneDrive\바탕 화면\excel_format_apply_new.py"
output_file = "excel_script_output.txt"  # 현재 디렉토리에 저장

try:
    print(f"파일 존재 여부: {os.path.exists(target_file)}")
    print(f"파일 실행을 시도합니다: {target_file}")
    
    # 현재 Python 인터프리터를 사용하여 파일 직접 실행 (결과 캡처 없이)
    print("직접 실행 시도 중...")
    os.system(f'python "{target_file}"')
    
    print("\n캡처 모드로 실행 시도 중...")
    # 현재 Python 인터프리터를 사용하여 파일 실행 (결과 캡처)
    result = subprocess.run([sys.executable, target_file], 
                          capture_output=True, 
                          text=True)
    
    # 결과를 파일로 저장
    with open(output_file, 'w', encoding='utf-8') as f:
        f.write("===== 표준 출력 =====\n")
        f.write(result.stdout)
        f.write("\n\n===== 표준 에러 =====\n")
        f.write(result.stderr)
        f.write(f"\n\n종료 코드: {result.returncode}")
    
    print(f"결과가 다음 파일에 저장되었습니다: {os.path.abspath(output_file)}")
    
except Exception as e:
    print(f"오류 발생: {e}") 