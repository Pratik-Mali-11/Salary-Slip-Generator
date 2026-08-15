
import openpyxl

def inspect_sheet(filepath):
    wb = openpyxl.load_workbook(filepath, data_only=True)
    ws = wb.active
    
    print('=== Headers (Row 1 to 3) ===')
    for row in [1, 2, 3]:
        print(f'Row {row}:')
        for col in range(1, ws.max_column + 1):
            val = ws.cell(row, col).value
            print(f'  Col {col}: {repr(val)}')
    
    print('\n=== Extracting col_mapping as in app.py ===')
    col_mapping = {}
    current_main = None
    for col in range(1, ws.max_column + 1):
        val2 = ws.cell(2, col).value
        if val2 is not None:
            current_main = str(val2).strip()
        val3 = ws.cell(3, col).value
        sub_h = str(val3).strip() if val3 is not None else ''
        col_mapping[col] = (current_main, sub_h)
        print(f'Col {col}: main={repr(current_main)}, sub={repr(sub_h)}')
    
    print('\n=== Testing find_col_idx ===')
    def find_col_idx(sub_name, main_name=None):
        for col_idx, (main_h, sub_h) in col_mapping.items():
            if sub_h.lower().strip() == sub_name.lower().strip() or \
               sub_name.lower().strip() in [s.lower().strip() for s in [sub_h, sub_h.replace('.', ''), sub_h.replace('/', ' '), sub_h.replace('-', ' ')]]:
                if main_name:
                    if main_h is None:
                        continue
                    if main_name.lower().strip() == 'salary of month actual':
                        if main_h.lower().strip().startswith('salary of') and main_h.lower().strip().endswith('actual'):
                            return col_idx
                    elif main_name.lower().strip() == main_h.lower().strip():
                        return col_idx
                else:
                    return col_idx
        return None
    
    print(f"find_col_idx('Basic', 'Gross SALARY') = {find_col_idx('Basic', 'Gross SALARY')}")
    print(f"find_col_idx('HRA', 'Gross SALARY') = {find_col_idx('HRA', 'Gross SALARY')}")
    print(f"find_col_idx('Adhoc', 'Gross SALARY') = {find_col_idx('Adhoc', 'Gross SALARY')}")
    print(f"find_col_idx('Special Allow', 'Gross SALARY') = {find_col_idx('Special Allow', 'Gross SALARY')}")
    print(f"find_col_idx('Gross Earning', 'Gross SALARY') = {find_col_idx('Gross Earning', 'Gross SALARY')}")
    
    print(f"\nfind_col_idx('Basic', 'salary of month actual') = {find_col_idx('Basic', 'salary of month actual')}")
    print(f"find_col_idx('HRA', 'salary of month actual') = {find_col_idx('HRA', 'salary of month actual')}")
    print(f"find_col_idx('Special Allow', 'salary of month actual') = {find_col_idx('Special Allow', 'salary of month actual')}")
    print(f"find_col_idx('Gross Earning', 'salary of month actual') = {find_col_idx('Gross Earning', 'salary of month actual')}")

inspect_sheet('uploads/099f9324-e7ad-48a5-ab01-2aefdd418ba9_base.xlsx')
