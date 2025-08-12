import os
import traceback
import pandas as pd
import datetime
import time
import tkinter as tk
from tkinter import filedialog, ttk, messagebox, scrolledtext
import threading
import sys
from io import StringIO
from openpyxl import load_workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill, numbers
from openpyxl.utils import get_column_letter
from openpyxl.workbook import Workbook

# 텍스트 출력을 GUI로 리다이렉트하기 위한 클래스
class TextRedirector:
    def __init__(self, text_widget):
        self.text_widget = text_widget
        self.buffer = StringIO()
        
    def write(self, string):
        self.buffer.write(string)
        self.text_widget.insert(tk.END, string)
        self.text_widget.see(tk.END)
        self.text_widget.update()
        
    def flush(self):
        pass

# 엑셀 파일에 서식 적용하는 함수
def apply_format_to_excel(excel_file, options):
    """
    엑셀 파일에 서식을 적용하는 함수
    
    Args:
        excel_file (str): 서식을 적용할 엑셀 파일 경로
        options (dict): 서식 옵션 설정
    
    Returns:
        str: 서식이 적용된 파일 경로
    """
    print(f'파일 읽는 중: {excel_file}')
    
    try:
        # 정렬을 위해 먼저 pandas로 데이터 읽기
        df_all = pd.read_excel(excel_file, sheet_name=None)
        
        # '전체 데이터' 시트 이외의 모든 시트에 대해 취득금액 기준 내림차순 정렬 적용
        sorted_data = {}
        sheet_quantity_totals = {}  # 시트별 총 수량을 저장할 딕셔너리
        
        for sheet_name, df in df_all.items():
            if sheet_name != '전체 데이터':
                print(f'시트 데이터 정렬 중: {sheet_name}')
                
                # 연번 열을 재정렬하기 위해 확인
                renumber_needed = '연번' in df.columns
                
                if '취득금액' in df.columns and options.get('sort_by_amount', True):
                    # 취득금액 열을 숫자로 변환 (컴마, 통화 기호 등 제거)
                    try:
                        df['취득금액'] = pd.to_numeric(df['취득금액'], errors='coerce')
                        # 취득금액 기준 내림차순 정렬
                        df_sorted = df.sort_values(by='취득금액', ascending=False)
                        
                        # 연번 다시 부여하기
                        if renumber_needed and options.get('renumber', True):
                            df_sorted['연번'] = range(1, len(df_sorted) + 1)
                            
                        sorted_data[sheet_name] = df_sorted
                    except Exception as e:
                        print(f'  정렬 중 오류 발생: {e}')
                        
                        # 연번 다시 부여하기
                        if renumber_needed and options.get('renumber', True):
                            df['연번'] = range(1, len(df) + 1)
                            
                        sorted_data[sheet_name] = df  # 원본 데이터 유지
                else:
                    # 연번 다시 부여하기
                    if renumber_needed and options.get('renumber', True):
                        df['연번'] = range(1, len(df) + 1)
                        
                    sorted_data[sheet_name] = df  # 취득금액 열이 없으면 원본 데이터 유지
                
                # 시트의 총 수량 계산
                if '수량' in df.columns:
                    total_quantity = df['수량'].sum()
                    sheet_quantity_totals[sheet_name] = total_quantity
                    print(f'  시트 {sheet_name}의 총 수량: {total_quantity}')
                else:
                    sheet_quantity_totals[sheet_name] = 0
            else:
                sorted_data[sheet_name] = df  # 전체 데이터는 정렬하지 않음
        
        # 정렬된 데이터로 새 엑셀 파일 생성
        base_name, ext = os.path.splitext(excel_file)
        timestamp = time.strftime("%Y%m%d_%H%M%S")
        sorted_file = f"{base_name}_sorted_{timestamp}{ext}"
        
        print(f'정렬된 데이터 저장 중: {sorted_file}')
        with pd.ExcelWriter(sorted_file, engine='openpyxl') as writer:
            # 전체 데이터 시트는 항상 첫 번째로 유지
            if '전체 데이터' in sorted_data:
                sorted_data['전체 데이터'].to_excel(writer, sheet_name='전체 데이터', index=False)
            
            # 나머지 시트들은 총 수량 기준으로 내림차순 정렬하여 저장
            sheet_names_by_quantity = sorted(sheet_quantity_totals.items(), key=lambda x: x[1], reverse=True)
            print(f'\n시트 정렬 순서 (수량 기준 내림차순):')
            for i, (sheet_name, quantity) in enumerate(sheet_names_by_quantity):
                print(f'{i+1}. {sheet_name}: {quantity}개')
                sorted_data[sheet_name].to_excel(writer, sheet_name=sheet_name, index=False)
        
        # 이제 서식 적용을 위해 openpyxl로 파일 열기
        wb = load_workbook(sorted_file)
        print(f'시트 개수: {len(wb.sheetnames)}개')
        
        # 각 시트에 서식 적용
        for sheet_idx, sheet_name in enumerate(wb.sheetnames):
            if sheet_name == '전체 데이터' and not options.get('format_all_sheets', False):
                print(f'전체 데이터 시트 건너뛰기...')
                continue  # 전체 데이터 시트는 건너뛰기
            
            print(f'서식 적용 중: {sheet_name} ({sheet_idx+1}/{len(wb.sheetnames)})')
            ws = wb[sheet_name]
            
            # 1. 열 너비 조정 및 취득금액 통화 서식 적용
            print('  열 너비 조정 및 통화 서식 적용 중...')
            currency_col_idx = None
            date_col_idx = None
            narrow_cols = []  # 단위, 수량, 상태, 반납사유, 연번 열의 인덱스
            
            for col_idx, column in enumerate(ws.columns, 1):
                col_letter = get_column_letter(col_idx)
                column_name = ws.cell(row=1, column=col_idx).value
                
                # 너비 조정
                if options.get('adjust_column_width', True):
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
            print(f'  데이터 크기: {data_rows}행 x {data_cols}열')
            
            # 2. 맨 위 여백 2줄 추가
            if options.get('add_header_space', True):
                print('  여백 추가 중...')
                ws.insert_rows(1, 2)
            
                # 3. 부서명/시트명 셀 병합 및 삽입
                print('  부서명/시트명 추가 중...')
                ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=data_cols)
                title_cell = ws.cell(row=1, column=1)
                title_cell.value = sheet_name
                title_cell.font = Font(bold=True, size=25)
                title_cell.alignment = Alignment(horizontal='left', vertical='center')
            
            # 4. 취득금액 열에 통화 서식 적용
            if currency_col_idx and options.get('apply_currency_format', True):
                print(f'  취득금액 통화 서식 적용 중...')
                header_offset = 3 if options.get('add_header_space', True) else 1
                for row_idx in range(header_offset + 1, data_rows + header_offset):
                    cell = ws.cell(row=row_idx, column=currency_col_idx)
                    if isinstance(cell.value, (int, float)):
                        cell.number_format = '#,##0원'
            
            # 5. 취득일자 열에 날짜 서식 적용 (시간 제거)
            if date_col_idx and options.get('apply_date_format', True):
                print(f'  취득일자 서식 적용 중...')
                header_offset = 3 if options.get('add_header_space', True) else 1
                for row_idx in range(header_offset + 1, data_rows + header_offset):
                    cell = ws.cell(row=row_idx, column=date_col_idx)
                    if cell.value:
                        # 날짜 형식이면 서식 변경
                        if isinstance(cell.value, datetime.datetime):
                            cell.value = cell.value.date()  # 시간 부분 제거
                        cell.number_format = 'yyyy-mm-dd'  # 날짜 서식 적용
            
            # 6. 총 수량 계산 및 추가
            if options.get('add_total_quantity', True):
                # 수량 열 인덱스 찾기
                print('  수량 열 찾는 중...')
                quantity_col_idx = None
                header_row = 3 if options.get('add_header_space', True) else 1
                for col_idx in range(1, data_cols + 1):
                    if ws.cell(row=header_row, column=col_idx).value == '수량':
                        quantity_col_idx = col_idx
                        break
                
                if quantity_col_idx:
                    print(f'  수량 열 찾음: {quantity_col_idx}열')
                    # 수량 합계 계산
                    total_quantity = 0
                    header_offset = 3 if options.get('add_header_space', True) else 1
                    for row_idx in range(header_offset + 1, data_rows + header_offset):
                        cell_value = ws.cell(row=row_idx, column=quantity_col_idx).value
                        if isinstance(cell_value, (int, float)):
                            total_quantity += cell_value
                    
                    print(f'  총 수량: {total_quantity}')
                    
                    # 총 수량 행 추가
                    total_row = data_rows + header_offset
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
                    print('  테두리 적용 중...')
                    for col_idx in range(1, data_cols + 1):
                        ws.cell(row=total_row, column=col_idx).border = thin_border
                else:
                    print('  수량 열을 찾을 수 없습니다.')
                    
            print(f'  {sheet_name} 시트 서식 적용 완료')
        
        # 결과 파일 저장
        formatted_file = f"{base_name}_formatted_{timestamp}{ext}"
        
        print(f'서식이 적용된 파일 저장 중: {formatted_file}')
        wb.save(formatted_file)
        
        # 중간 파일 삭제
        if options.get('delete_temp_files', True):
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

# 시트 분리 함수
def create_sheets_by_column(excel_file, column_name, options=None):
    """
    엑셀 파일에서 특정 열(행 레이블)을 기준으로 각 고유값마다 새로운 시트를 만드는 함수
    
    Args:
        excel_file (str): 입력 엑셀 파일 경로
        column_name (str): 행 레이블로 사용할 열 이름
        options (dict): 옵션 설정
    
    Returns:
        str: 시트가 분리된 파일 경로
    """
    if options is None:
        options = {}
    
    # 파일 경로 정규화
    excel_file = excel_file.strip().strip('"').strip("'")
    
    # 현재 시간을 파일명에 추가하여 중복 방지
    timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    
    # 출력 파일 경로 설정
    base_name, ext = os.path.splitext(excel_file)
    output_file = f"{base_name}_분리_{timestamp}{ext}"
    
    print(f'파일 읽는 중: {excel_file}')
    print(f'출력 파일 경로: {output_file}')
    
    try:
        # 엑셀 파일 읽기
        xl = pd.ExcelFile(excel_file)
        sheet_names = xl.sheet_names
        print(f'시트 목록: {", ".join(sheet_names)}')
        
        # 첫 번째 시트 또는 사용자가 지정한 시트를 읽기
        sheet_name = 0  # 기본값은 첫 번째 시트
        df = pd.read_excel(excel_file, sheet_name=sheet_name)
        print(f'사용 가능한 열 목록: {", ".join(df.columns)}')
        
        # 지정된 행 레이블 열 확인
        if column_name not in df.columns:
            print(f'경고: {column_name} 열을 찾을 수 없습니다.')
            print(f'사용 가능한 열: {", ".join(df.columns)}')
            return None
        
        # 고유값 가져오기
        unique_labels = df[column_name].dropna().unique()
        print(f'{column_name} 기준 고유값: {len(unique_labels)}개')
        
        # Excel 쓰기 위한 ExcelWriter 객체 생성
        with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
            # 원본 데이터도 저장
            df.to_excel(writer, sheet_name='전체 데이터', index=False)
            
            # 각 고유값에 대한 시트 생성
            for label in unique_labels:
                # 해당 레이블에 맞는 데이터만 필터링
                df_filtered = df[df[column_name] == label]
                
                # 시트 이름으로 사용할 수 없는 문자 처리
                sheet_name = str(label)
                # 시트 이름 길이 제한 (31자)
                if len(sheet_name) > 31:
                    sheet_name = sheet_name[:28] + '...'
                # 시트 이름에 사용할 수 없는 문자 제거
                invalid_chars = [':', '\\', '/', '?', '*', '[', ']']
                for char in invalid_chars:
                    sheet_name = sheet_name.replace(char, '_')
                
                # 데이터를 시트로 저장
                df_filtered.to_excel(writer, sheet_name=sheet_name, index=False)
                print(f'시트 생성 완료: {sheet_name} (행 수: {len(df_filtered)})')
        
        print(f'파일 저장 완료: {output_file}')
        print(f'총 {len(unique_labels)}개의 시트가 생성되었습니다.')
        
        # 서식 적용 옵션이 있으면 서식 적용
        if options.get('apply_format', True):
            print('시트 서식 적용 중...')
            format_options = {
                'sort_by_amount': options.get('sort_by_amount', True),
                'renumber': options.get('renumber', True),
                'adjust_column_width': options.get('adjust_column_width', True),
                'add_header_space': options.get('add_header_space', True),
                'apply_currency_format': options.get('apply_currency_format', True),
                'apply_date_format': options.get('apply_date_format', True),
                'add_total_quantity': options.get('add_total_quantity', True),
                'format_all_sheets': options.get('format_all_sheets', False),
                'delete_temp_files': options.get('delete_temp_files', True)
            }
            formatted_file = apply_format_to_excel(output_file, format_options)
            
            if formatted_file:
                print(f'서식 적용 완료: {formatted_file}')
                return formatted_file
        
        return output_file
        
    except Exception as e:
        print(f'오류 발생: {e}')
        print(traceback.format_exc())
        return None

# GUI 클래스
class ExcelToolApp:
    def __init__(self, root):
        self.root = root
        self.root.title("엑셀 도구")
        self.root.geometry("900x700")
        self.root.minsize(800, 600)
        self.setup_styles()
        self.create_widgets()
        self.running = False
        self.input_file = ""
        
    def setup_styles(self):
        # 스타일 설정
        style = ttk.Style()
        style.configure('TButton', font=('맑은 고딕', 11))
        style.configure('TLabel', font=('맑은 고딕', 11))
        style.configure('TCheckbutton', font=('맑은 고딕', 11))
        style.configure('Header.TLabel', font=('맑은 고딕', 16, 'bold'))
        style.configure('Option.TFrame', padding=10, relief='groove')
        
    def create_widgets(self):
        # 메인 프레임
        main_frame = ttk.Frame(self.root, padding=20)
        main_frame.pack(fill=tk.BOTH, expand=True)
        
        # 제목
        header_label = ttk.Label(main_frame, text="엑셀 도구", style='Header.TLabel')
        header_label.pack(pady=(0, 20))
        
        # 노트북 (탭) 생성
        self.notebook = ttk.Notebook(main_frame)
        self.notebook.pack(fill=tk.BOTH, expand=True)
        
        # 서식 적용 탭
        format_tab = ttk.Frame(self.notebook)
        self.notebook.add(format_tab, text="서식 적용")
        self.create_format_tab(format_tab)
        
        # 시트 분리 탭
        split_tab = ttk.Frame(self.notebook)
        self.notebook.add(split_tab, text="시트 분리")
        self.create_split_tab(split_tab)
        
        # 상태 표시줄
        self.status_var = tk.StringVar()
        self.status_var.set("준비")
        status_bar = ttk.Label(main_frame, textvariable=self.status_var, relief=tk.SUNKEN, anchor=tk.W)
        status_bar.pack(fill=tk.X, side=tk.BOTTOM, pady=(5, 0))
        
        # 하단 버튼
        bottom_frame = ttk.Frame(main_frame)
        bottom_frame.pack(fill=tk.X, side=tk.BOTTOM, pady=10)
        
        # 결과 폴더 열기 버튼
        self.open_folder_button = ttk.Button(bottom_frame, text="결과 폴더 열기", command=self.open_output_folder)
        self.open_folder_button.pack(side=tk.RIGHT, padx=5)
        
        # 로그 클리어 버튼
        ttk.Button(bottom_frame, text="로그 지우기", command=self.clear_log).pack(side=tk.RIGHT, padx=5)
    
    def create_format_tab(self, parent):
        # 왼쪽 패널 (파일 선택 및 옵션)
        left_panel = ttk.Frame(parent)
        left_panel.pack(side=tk.LEFT, fill=tk.Y, padx=(0, 10))
        
        # 파일 선택 프레임
        file_frame = ttk.LabelFrame(left_panel, text="파일 선택", padding=10)
        file_frame.pack(fill=tk.X, padx=5, pady=5)
        
        # 입력 파일 선택
        ttk.Label(file_frame, text="엑셀 파일:").pack(anchor='w', pady=(0, 5))
        
        file_select_frame = ttk.Frame(file_frame)
        file_select_frame.pack(fill=tk.X, pady=5)
        
        self.format_input_file_entry = ttk.Entry(file_select_frame)
        self.format_input_file_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 5))
        ttk.Button(file_select_frame, text="찾아보기", command=lambda: self.browse_input_file(self.format_input_file_entry)).pack(side=tk.RIGHT)
        
        # 서식 옵션 프레임
        options_frame = ttk.LabelFrame(left_panel, text="서식 옵션", padding=10)
        options_frame.pack(fill=tk.BOTH, expand=True, padx=5, pady=10)
        
        # 서식 옵션 체크박스들
        self.format_options = {}
        
        # 정렬 옵션
        sort_frame = ttk.Frame(options_frame)
        sort_frame.pack(fill=tk.X, pady=5)
        
        ttk.Label(sort_frame, text="정렬 옵션:").pack(anchor='w')
        
        self.sort_by_amount_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(sort_frame, text="취득금액 기준 내림차순 정렬", 
                         variable=self.sort_by_amount_var).pack(anchor='w', padx=20)
        
        self.renumber_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(sort_frame, text="연번 재부여", 
                         variable=self.renumber_var).pack(anchor='w', padx=20)
        
        # 서식 옵션
        format_frame = ttk.Frame(options_frame)
        format_frame.pack(fill=tk.X, pady=5)
        
        ttk.Label(format_frame, text="서식 옵션:").pack(anchor='w')
        
        self.adjust_column_width_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(format_frame, text="열 너비 자동 조정", 
                         variable=self.adjust_column_width_var).pack(anchor='w', padx=20)
        
        self.add_header_space_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(format_frame, text="상단 여백 및 제목 추가", 
                         variable=self.add_header_space_var).pack(anchor='w', padx=20)
        
        self.apply_currency_format_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(format_frame, text="취득금액 통화 서식 적용", 
                         variable=self.apply_currency_format_var).pack(anchor='w', padx=20)
        
        self.apply_date_format_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(format_frame, text="취득일자 날짜 서식 적용", 
                         variable=self.apply_date_format_var).pack(anchor='w', padx=20)
        
        self.add_total_quantity_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(format_frame, text="총 수량 계산 및 추가", 
                         variable=self.add_total_quantity_var).pack(anchor='w', padx=20)
        
        # 기타 옵션
        other_frame = ttk.Frame(options_frame)
        other_frame.pack(fill=tk.X, pady=5)
        
        ttk.Label(other_frame, text="기타 옵션:").pack(anchor='w')
        
        self.format_all_sheets_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(other_frame, text="'전체 데이터' 시트에도 서식 적용", 
                         variable=self.format_all_sheets_var).pack(anchor='w', padx=20)
        
        self.delete_temp_files_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(other_frame, text="임시 파일 삭제", 
                         variable=self.delete_temp_files_var).pack(anchor='w', padx=20)
        
        # 실행 버튼
        self.format_run_button = ttk.Button(left_panel, text="서식 적용 실행", command=self.run_format_process)
        self.format_run_button.pack(pady=10, fill=tk.X)
        
        # 오른쪽 패널 (로그 출력)
        right_panel = ttk.Frame(parent)
        right_panel.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True)
        
        # 로그 출력 영역
        log_frame = ttk.LabelFrame(right_panel, text="처리 로그")
        log_frame.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)
        
        # 로그 텍스트 위젯
        self.format_log_text = scrolledtext.ScrolledText(log_frame, wrap=tk.WORD)
        self.format_log_text.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)
    
    def create_split_tab(self, parent):
        # 왼쪽 패널 (파일 선택 및 옵션)
        left_panel = ttk.Frame(parent)
        left_panel.pack(side=tk.LEFT, fill=tk.Y, padx=(0, 10))
        
        # 파일 선택 프레임
        file_frame = ttk.LabelFrame(left_panel, text="파일 선택", padding=10)
        file_frame.pack(fill=tk.X, padx=5, pady=5)
        
        # 입력 파일 선택
        ttk.Label(file_frame, text="엑셀 파일:").pack(anchor='w', pady=(0, 5))
        
        file_select_frame = ttk.Frame(file_frame)
        file_select_frame.pack(fill=tk.X, pady=5)
        
        self.split_input_file_entry = ttk.Entry(file_select_frame)
        self.split_input_file_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 5))
        ttk.Button(file_select_frame, text="찾아보기", command=lambda: self.browse_input_file(self.split_input_file_entry)).pack(side=tk.RIGHT)
        
        # 열 선택 프레임
        column_frame = ttk.LabelFrame(left_panel, text="분리 기준 열", padding=10)
        column_frame.pack(fill=tk.X, padx=5, pady=10)
        
        ttk.Label(column_frame, text="분리할 열 이름:").pack(anchor='w', pady=(0, 5))
        
        self.column_name_entry = ttk.Entry(column_frame)
        self.column_name_entry.pack(fill=tk.X, pady=5)
        
        # 서식 옵션 프레임
        options_frame = ttk.LabelFrame(left_panel, text="서식 옵션", padding=10)
        options_frame.pack(fill=tk.BOTH, expand=True, padx=5, pady=10)
        
        # 서식 옵션 체크박스들
        self.split_options = {}
        
        # 정렬 옵션
        sort_frame = ttk.Frame(options_frame)
        sort_frame.pack(fill=tk.X, pady=5)
        
        ttk.Label(sort_frame, text="정렬 옵션:").pack(anchor='w')
        
        self.split_sort_by_amount_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(sort_frame, text="취득금액 기준 내림차순 정렬", 
                         variable=self.split_sort_by_amount_var).pack(anchor='w', padx=20)
        
        self.split_renumber_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(sort_frame, text="연번 재부여", 
                         variable=self.split_renumber_var).pack(anchor='w', padx=20)
        
        # 서식 옵션
        format_frame = ttk.Frame(options_frame)
        format_frame.pack(fill=tk.X, pady=5)
        
        ttk.Label(format_frame, text="서식 옵션:").pack(anchor='w')
        
        self.split_adjust_column_width_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(format_frame, text="열 너비 자동 조정", 
                         variable=self.split_adjust_column_width_var).pack(anchor='w', padx=20)
        
        self.split_add_header_space_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(format_frame, text="상단 여백 및 제목 추가", 
                         variable=self.split_add_header_space_var).pack(anchor='w', padx=20)
        
        self.split_apply_currency_format_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(format_frame, text="취득금액 통화 서식 적용", 
                         variable=self.split_apply_currency_format_var).pack(anchor='w', padx=20)
        
        self.split_apply_date_format_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(format_frame, text="취득일자 날짜 서식 적용", 
                         variable=self.split_apply_date_format_var).pack(anchor='w', padx=20)
        
        self.split_add_total_quantity_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(format_frame, text="총 수량 계산 및 추가", 
                         variable=self.split_add_total_quantity_var).pack(anchor='w', padx=20)
        
        # 기타 옵션
        other_frame = ttk.Frame(options_frame)
        other_frame.pack(fill=tk.X, pady=5)
        
        ttk.Label(other_frame, text="기타 옵션:").pack(anchor='w')
        
        self.split_format_all_sheets_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(other_frame, text="'전체 데이터' 시트에도 서식 적용", 
                         variable=self.split_format_all_sheets_var).pack(anchor='w', padx=20)
        
        self.split_delete_temp_files_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(other_frame, text="임시 파일 삭제", 
                         variable=self.split_delete_temp_files_var).pack(anchor='w', padx=20)
        
        # 실행 버튼
        self.split_run_button = ttk.Button(left_panel, text="시트 분리 실행", command=self.run_split_process)
        self.split_run_button.pack(pady=10, fill=tk.X)
        
        # 오른쪽 패널 (로그 출력)
        right_panel = ttk.Frame(parent)
        right_panel.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True)
        
        # 로그 출력 영역
        log_frame = ttk.LabelFrame(right_panel, text="처리 로그")
        log_frame.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)
        
        # 로그 텍스트 위젯
        self.split_log_text = scrolledtext.ScrolledText(log_frame, wrap=tk.WORD)
        self.split_log_text.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)
    
    def browse_input_file(self, entry_widget):
        filetypes = [("Excel 파일", "*.xlsx *.xls"), ("모든 파일", "*.*")]
        filename = filedialog.askopenfilename(
            title="엑셀 파일 선택",
            filetypes=filetypes
        )
        if filename:
            entry_widget.delete(0, tk.END)
            entry_widget.insert(0, filename)
    
    def run_format_process(self):
        # 이미 실행 중인 경우 방지
        if self.running:
            messagebox.showwarning("경고", "이미 처리가 진행 중입니다. 완료될 때까지 기다려주세요.")
            return
        
        # 입력 파일 유효성 검사
        input_file = self.format_input_file_entry.get().strip()
        if not input_file:
            messagebox.showerror("오류", "엑셀 파일을 선택해주세요.")
            return
        
        if not os.path.exists(input_file):
            messagebox.showerror("오류", f"파일이 존재하지 않습니다: {input_file}")
            return
        
        # 옵션 수집
        options = {
            'sort_by_amount': self.sort_by_amount_var.get(),
            'renumber': self.renumber_var.get(),
            'adjust_column_width': self.adjust_column_width_var.get(),
            'add_header_space': self.add_header_space_var.get(),
            'apply_currency_format': self.apply_currency_format_var.get(),
            'apply_date_format': self.apply_date_format_var.get(),
            'add_total_quantity': self.add_total_quantity_var.get(),
            'format_all_sheets': self.format_all_sheets_var.get(),
            'delete_temp_files': self.delete_temp_files_var.get()
        }
        
        # 실행 준비
        self.clear_log(self.format_log_text)
        self.running = True
        self.format_run_button.config(state=tk.DISABLED)
        self.status_var.set("서식 적용 중...")
        
        # 표준 출력 리다이렉션
        old_stdout = sys.stdout
        sys.stdout = TextRedirector(self.format_log_text)
        
        # 별도 스레드에서 처리 실행
        thread = threading.Thread(target=self.format_process_thread, args=(input_file, options))
        thread.daemon = True
        thread.start()
    
    def format_process_thread(self, input_file, options):
        try:
            print("엑셀 파일 서식 적용 시작...")
            formatted_file = apply_format_to_excel(input_file, options)
            
            if formatted_file:
                print(f'\n서식 적용이 완료되었습니다. 파일: {formatted_file}')
                
                # 메시지 박스 표시
                self.root.after(0, lambda: messagebox.showinfo("완료", f"서식 적용이 완료되었습니다.\n\n파일: {formatted_file}"))
                
                # 출력 폴더 버튼 활성화
                self.output_dir = os.path.dirname(formatted_file)
                self.root.after(0, lambda: self.open_folder_button.config(state=tk.NORMAL))
            else:
                print('\n서식 적용 중 오류가 발생했습니다.')
                self.root.after(0, lambda: messagebox.showerror("오류", "서식 적용 중 오류가 발생했습니다."))
        
        except Exception as e:
            print(f'오류 발생: {e}')
            print(traceback.format_exc())
            self.root.after(0, lambda: messagebox.showerror("오류", f"처리 중 오류가 발생했습니다: {e}"))
        
        finally:
            # 리소스 정리
            sys.stdout = sys.__stdout__
            self.running = False
            self.root.after(0, lambda: self.format_run_button.config(state=tk.NORMAL))
            self.root.after(0, lambda: self.status_var.set("준비"))
    
    def run_split_process(self):
        # 이미 실행 중인 경우 방지
        if self.running:
            messagebox.showwarning("경고", "이미 처리가 진행 중입니다. 완료될 때까지 기다려주세요.")
            return
        
        # 입력 파일 유효성 검사
        input_file = self.split_input_file_entry.get().strip()
        if not input_file:
            messagebox.showerror("오류", "엑셀 파일을 선택해주세요.")
            return
        
        if not os.path.exists(input_file):
            messagebox.showerror("오류", f"파일이 존재하지 않습니다: {input_file}")
            return
        
        # 열 이름 유효성 검사
        column_name = self.column_name_entry.get().strip()
        if not column_name:
            messagebox.showerror("오류", "분리할 열 이름을 입력해주세요.")
            return
        
        # 옵션 수집
        options = {
            'apply_format': True,
            'sort_by_amount': self.split_sort_by_amount_var.get(),
            'renumber': self.split_renumber_var.get(),
            'adjust_column_width': self.split_adjust_column_width_var.get(),
            'add_header_space': self.split_add_header_space_var.get(),
            'apply_currency_format': self.split_apply_currency_format_var.get(),
            'apply_date_format': self.split_apply_date_format_var.get(),
            'add_total_quantity': self.split_add_total_quantity_var.get(),
            'format_all_sheets': self.split_format_all_sheets_var.get(),
            'delete_temp_files': self.split_delete_temp_files_var.get()
        }
        
        # 실행 준비
        self.clear_log(self.split_log_text)
        self.running = True
        self.split_run_button.config(state=tk.DISABLED)
        self.status_var.set("시트 분리 중...")
        
        # 표준 출력 리다이렉션
        old_stdout = sys.stdout
        sys.stdout = TextRedirector(self.split_log_text)
        
        # 별도 스레드에서 처리 실행
        thread = threading.Thread(target=self.split_process_thread, args=(input_file, column_name, options))
        thread.daemon = True
        thread.start()
    
    def split_process_thread(self, input_file, column_name, options):
        try:
            print("엑셀 파일 시트 분리 시작...")
            split_file = create_sheets_by_column(input_file, column_name, options)
            
            if split_file:
                print(f'\n시트 분리가 완료되었습니다. 파일: {split_file}')
                
                # 메시지 박스 표시
                self.root.after(0, lambda: messagebox.showinfo("완료", f"시트 분리가 완료되었습니다.\n\n파일: {split_file}"))
                
                # 출력 폴더 버튼 활성화
                self.output_dir = os.path.dirname(split_file)
                self.root.after(0, lambda: self.open_folder_button.config(state=tk.NORMAL))
            else:
                print('\n시트 분리 중 오류가 발생했습니다.')
                self.root.after(0, lambda: messagebox.showerror("오류", "시트 분리 중 오류가 발생했습니다."))
        
        except Exception as e:
            print(f'오류 발생: {e}')
            print(traceback.format_exc())
            self.root.after(0, lambda: messagebox.showerror("오류", f"처리 중 오류가 발생했습니다: {e}"))
        
        finally:
            # 리소스 정리
            sys.stdout = sys.__stdout__
            self.running = False
            self.root.after(0, lambda: self.split_run_button.config(state=tk.NORMAL))
            self.root.after(0, lambda: self.status_var.set("준비"))
    
    def open_output_folder(self):
        if hasattr(self, 'output_dir') and os.path.exists(self.output_dir):
            os.startfile(self.output_dir)
        else:
            messagebox.showerror("오류", "출력 폴더가 존재하지 않습니다.")
    
    def clear_log(self, log_text):
        log_text.delete(1.0, tk.END)

# 메인 함수
if __name__ == "__main__":
    root = tk.Tk()
    app = ExcelToolApp(root)
    root.mainloop() 