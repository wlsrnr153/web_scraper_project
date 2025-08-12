import os
import traceback
import pandas as pd
import datetime
import time
from openpyxl import load_workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill, numbers
from openpyxl.utils import get_column_letter
from openpyxl.workbook import Workbook

def split_excel_sheets(input_file, output_dir=None):
    """
    엑셀 파일의 여러 시트를 개별 파일로 분리하는 함수
    
    Args:
        input_file (str): 분리할 엑셀 파일 경로
        output_dir (str, optional): 출력 디렉토리. 지정하지 않으면 입력 파일과 같은 디렉토리에 저장
    
    Returns:
        list: 생성된 파일 경로 목록
    """
    print(f'파일 읽는 중: {input_file}')
    
    try:
        # 출력 디렉토리 설정
        if output_dir is None:
            output_dir = os.path.dirname(input_file)
            if not output_dir:
                output_dir = os.getcwd()
        
        # 디렉토리가 없으면 생성
        if not os.path.exists(output_dir):
            os.makedirs(output_dir)
            print(f'출력 디렉토리 생성: {output_dir}')
        
        # 파일명 준비
        base_name = os.path.basename(input_file)
        file_name, file_ext = os.path.splitext(base_name)
        timestamp = time.strftime("%Y%m%d_%H%M%S")
        
        # 엑셀 파일 읽기
        excel_file = pd.ExcelFile(input_file)
        sheet_names = excel_file.sheet_names
        print(f'발견된 시트: {len(sheet_names)}개')
        
        # 결과 파일 목록
        result_files = []
        
        # 각 시트를 개별 파일로 저장
        for i, sheet_name in enumerate(sheet_names):
            print(f'시트 처리 중: {sheet_name} ({i+1}/{len(sheet_names)})')
            
            # 시트 데이터 읽기
            df = pd.read_excel(input_file, sheet_name=sheet_name)
            
            # 안전한 파일명 만들기 (특수문자 제거)
            safe_sheet_name = "".join([c if c.isalnum() or c in [' ', '_', '-'] else '_' for c in sheet_name])
            
            # 출력 파일 경로
            output_file = os.path.join(output_dir, f"{file_name}_{safe_sheet_name}_{timestamp}{file_ext}")
            
            # 파일 저장
            df.to_excel(output_file, index=False)
            print(f'  저장 완료: {output_file}')
            
            # 결과 목록에 추가
            result_files.append(output_file)
            
        return result_files
    
    except Exception as e:
        print(f'엑셀 시트 분리 중 오류 발생: {e}')
        print(traceback.format_exc())
        return []

def apply_format_to_excel(excel_file):
    """
    엑셀 파일에 서식을 적용하는 함수
    
    Args:
        excel_file (str): 서식을 적용할 엑셀 파일 경로
    
    Returns:
        str: 서식이 적용된 파일 경로
    """
    print(f'파일 읽는 중: {excel_file}')
    
    try:
        # 정렬을 위해 먼저 pandas로 데이터 읽기
        df = pd.read_excel(excel_file)
        
        # 연번 열을 재정렬하기 위해 확인
        renumber_needed = '연번' in df.columns
        
        # 취득금액 열이 있으면 내림차순 정렬
        if '취득금액' in df.columns:
            # 취득금액 열을 숫자로 변환 (컴마, 통화 기호 등 제거)
            try:
                df['취득금액'] = pd.to_numeric(df['취득금액'], errors='coerce')
                # 취득금액 기준 내림차순 정렬
                df_sorted = df.sort_values(by='취득금액', ascending=False)
                
                # 연번 다시 부여하기
                if renumber_needed:
                    df_sorted['연번'] = range(1, len(df_sorted) + 1)
                
                df = df_sorted
            except Exception as e:
                print(f'  정렬 중 오류 발생: {e}')
                
                # 연번 다시 부여하기
                if renumber_needed:
                    df['연번'] = range(1, len(df) + 1)
        else:
            # 연번 다시 부여하기
            if renumber_needed:
                df['연번'] = range(1, len(df) + 1)
        
        # 정렬된 데이터로 새 엑셀 파일 생성
        base_name, ext = os.path.splitext(excel_file)
        sorted_file = f"{base_name}_sorted{ext}"
        
        print(f'정렬된 데이터 저장 중: {sorted_file}')
        df.to_excel(sorted_file, index=False)
        
        # 이제 서식 적용을 위해 openpyxl로 파일 열기
        wb = load_workbook(sorted_file)
        ws = wb.active
        
        # 1. 열 너비 조정 및 취득금액 통화 서식 적용
        print('열 너비 조정 및 통화 서식 적용 중...')
        currency_col_idx = None
        date_col_idx = None
        narrow_cols = []  # 단위, 수량, 상태, 반납사유, 연번 열의 인덱스
        
        for col_idx, column in enumerate(ws.columns, 1):
            col_letter = get_column_letter(col_idx)
            column_name = ws.cell(row=1, column=col_idx).value
            
            # 너비 조정
            if column_name in ['품  명', '품명']:
                ws.column_dimensions[col_letter].width = 30
            elif column_name == '규격':
                ws.column_dimensions[col_letter].width = 75
            elif column_name in ['단위', '수량', '상태', '반납사유', '연번']:
                ws.column_dimensions[col_letter].width = 10
                narrow_cols.append(col_idx)
            else:
                ws.column_dimensions[col_letter].width = 25
            
            # 취득금액 열 인덱스 저장
            if column_name == '취득금액':
                currency_col_idx = col_idx
            
            # 취득일자 열 인덱스 저장
            if column_name == '취득일자':
                date_col_idx = col_idx
        
        # 데이터 영역 찾기
        data_rows = ws.max_row
        data_cols = ws.max_column
        print(f'데이터 크기: {data_rows}행 x {data_cols}열')
        
        # 2. 맨 위 여백 2줄 추가
        print('여백 추가 중...')
        ws.insert_rows(1, 2)
        
        # 3. 시트명 셀 병합 및 삽입
        print('시트명 추가 중...')
        # 파일명에서 시트명 추출
        sheet_name = os.path.basename(excel_file).split('_')[1]  # 파일명 형식: filename_sheetname_timestamp.xlsx
        
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=data_cols)
        title_cell = ws.cell(row=1, column=1)
        title_cell.value = sheet_name
        title_cell.font = Font(bold=True, size=25)
        title_cell.alignment = Alignment(horizontal='left', vertical='center')
        
        # 4. 취득금액 열에 통화 서식 적용
        if currency_col_idx:
            print(f'취득금액 통화 서식 적용 중...')
            for row_idx in range(4, data_rows + 3):  # +3은 헤더 및 추가한 행 때문
                cell = ws.cell(row=row_idx, column=currency_col_idx)
                if isinstance(cell.value, (int, float)):
                    cell.number_format = '#,##0원'
        
        # 5. 취득일자 열에 날짜 서식 적용 (시간 제거)
        if date_col_idx:
            print(f'취득일자 서식 적용 중...')
            for row_idx in range(4, data_rows + 3):  # +3은 헤더 및 추가한 행 때문
                cell = ws.cell(row=row_idx, column=date_col_idx)
                if cell.value:
                    # 날짜 형식이면 서식 변경
                    if isinstance(cell.value, datetime.datetime):
                        cell.value = cell.value.date()  # 시간 부분 제거
                    cell.number_format = 'yyyy-mm-dd'  # 날짜 서식 적용
        
        # 6. 총 수량 계산 및 추가
        # 수량 열 인덱스 찾기
        print('수량 열 찾는 중...')
        quantity_col_idx = None
        for col_idx in range(1, data_cols + 1):
            if ws.cell(row=3, column=col_idx).value == '수량':
                quantity_col_idx = col_idx
                break
        
        if quantity_col_idx:
            print(f'수량 열 찾음: {quantity_col_idx}열')
            # 수량 합계 계산
            total_quantity = 0
            for row_idx in range(4, data_rows + 3):  # +3은 헤더 및 추가한 행 때문
                cell_value = ws.cell(row=row_idx, column=quantity_col_idx).value
                if isinstance(cell_value, (int, float)):
                    total_quantity += cell_value
            
            print(f'총 수량: {total_quantity}')
            
            # 총 수량 행 추가
            total_row = data_rows + 3
            ws.merge_cells(start_row=total_row, start_column=1, end_row=total_row, end_column=quantity_col_idx-1)
            
            # 총 수량 텍스트 셀
            total_text_cell = ws.cell(row=total_row, column=1)
            total_text_cell.value = "총 수량:"
            total_text_cell.font = Font(bold=True, size=25)
            total_text_cell.alignment = Alignment(horizontal='right', vertical='center')
            
            # 총 수량 값 셀
            total_cell = ws.cell(row=total_row, column=quantity_col_idx)
            total_cell.value = total_quantity
            total_cell.font = Font(bold=True, size=25)
            total_cell.alignment = Alignment(horizontal='center', vertical='center')
            
            # 테두리 스타일 
            thin_border = Border(
                left=Side(style='thin'), 
                right=Side(style='thin'),
                top=Side(style='thin'),
                bottom=Side(style='thin')
            )
            
            # 총 수량 행에 테두리 적용
            print('테두리 적용 중...')
            for col_idx in range(1, data_cols + 1):
                ws.cell(row=total_row, column=col_idx).border = thin_border
        else:
            print('수량 열을 찾을 수 없습니다.')
        
        # 결과 파일 저장
        base, ext = os.path.splitext(sorted_file)
        formatted_file = f"{base}_formatted{ext}"
        
        print(f'서식이 적용된 파일 저장 중: {formatted_file}')
        wb.save(formatted_file)
        
        # 중간 파일 삭제
        try:
            os.remove(sorted_file)
            print(f'중간 파일 삭제: {sorted_file}')
        except:
            print(f'중간 파일 삭제 실패: {sorted_file}')
        
        return formatted_file
    
    except Exception as e:
        print(f'오류 발생: {e}')
        print(traceback.format_exc())
        return None

def process_excel_file(input_file, output_dir=None):
    """
    엑셀 파일을 처리하는 메인 함수
    
    Args:
        input_file (str): 처리할 엑셀 파일 경로
        output_dir (str, optional): 출력 디렉토리. 지정하지 않으면 입력 파일과 같은 디렉토리에 저장
    
    Returns:
        list: 처리된 파일 경로 목록
    """
    try:
        # 1. 엑셀 파일의 시트를 개별 파일로 분리
        split_files = split_excel_sheets(input_file, output_dir)
        
        if not split_files:
            print('시트 분리 실패')
            return []
        
        # 2. 각 분리된 파일에 서식 적용
        formatted_files = []
        for i, file in enumerate(split_files):
            print(f'\n[{i+1}/{len(split_files)}] 파일 서식 적용 중: {file}')
            formatted_file = apply_format_to_excel(file)
            
            if formatted_file:
                formatted_files.append(formatted_file)
                
                # 중간 파일 삭제
                try:
                    os.remove(file)
                    print(f'중간 파일 삭제: {file}')
                except:
                    print(f'중간 파일 삭제 실패: {file}')
        
        return formatted_files
    
    except Exception as e:
        print(f'파일 처리 중 오류 발생: {e}')
        print(traceback.format_exc())
        return []

if __name__ == '__main__':
    # 사용자 입력 받기
    try:
        print("엑셀 시트 분리 및 서식 적용 프로그램")
        print("-" * 40)
        
        excel_file = input('처리할 엑셀 파일의 경로를 입력하세요: ').strip().strip('"').strip("'")
        
        if not os.path.exists(excel_file):
            print(f'파일이 존재하지 않습니다: {excel_file}')
        else:
            # 출력 디렉토리 지정 (선택 사항)
            output_dir = input('출력 디렉토리를 입력하세요 (기본값: 입력 파일과 같은 위치): ').strip().strip('"').strip("'")
            if not output_dir:
                output_dir = None
            
            # 프로세스 실행
            print("\n엑셀 파일 처리 시작...")
            formatted_files = process_excel_file(excel_file, output_dir)
            
            if formatted_files:
                print(f'\n처리 완료! 총 {len(formatted_files)}개 파일이 생성되었습니다:')
                for i, file in enumerate(formatted_files):
                    print(f'  {i+1}. {file}')
            else:
                print('\n처리 실패: 출력 파일이 생성되지 않았습니다')
    
    except Exception as e:
        print(f'오류 발생: {e}')
        print(traceback.format_exc()) 