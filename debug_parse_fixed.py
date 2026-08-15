
import openpyxl

def inspect_sheet(filepath):
    wb = openpyxl.load_workbook(filepath, data_only=True)
    ws = wb.active
    
    print('=== Extracting col_mapping ===')
    col_mapping = {}
    current_main = None
    for col in range(1, ws.max_column + 1):
        val2 = ws.cell(2, col).value
        if val2 is not None:
            current_main = str(val2).strip()
        val3 = ws.cell(3, col).value
        sub_h = str(val3).strip() if val3 is not None else ''
        col_mapping[col] = (current_main, sub_h)
    
    print('\n=== Testing find_col_idx (fixed) ===')
    def find_col_idx(sub_name, main_name=None):
        for col_idx, (main_h, sub_h) in col_mapping.items():
            if sub_h.lower().strip() == sub_name.lower().strip() or \
               sub_name.lower().strip() in [s.lower().strip() for s in [sub_h, sub_h.replace('.', ''), sub_h.replace('/', ' '), sub_h.replace('-', ' ')]]:
                if main_name:
                    if main_h is None:
                        continue
                    if main_name.lower().strip() == 'salary of month actual':
                        if main_h.lower().strip().startswith('salary of'):
                            return col_idx
                    elif main_name.lower().strip() == 'actual salary':
                        if main_h.lower().strip() == 'actual salary':
                            return col_idx
                    elif main_name.lower().strip() == main_h.lower().strip():
                        return col_idx
                else:
                    return col_idx
        return None
    
    print(f"find_col_idx('Basic', 'actual salary') = {find_col_idx('Basic', 'actual salary')}")
    print(f"find_col_idx('HRA', 'actual salary') = {find_col_idx('HRA', 'actual salary')}")
    print(f"find_col_idx('Adhoc', 'actual salary') = {find_col_idx('Adhoc', 'actual salary')}")
    print(f"find_col_idx('Special Allow', 'actual salary') = {find_col_idx('Special Allow', 'actual salary')}")
    print(f"find_col_idx('Gross Earning', 'actual salary') = {find_col_idx('Gross Earning', 'actual salary')}")
    
    print(f"\nfind_col_idx('Basic', 'salary of month actual') = {find_col_idx('Basic', 'salary of month actual')}")
    print(f"find_col_idx('HRA', 'salary of month actual') = {find_col_idx('HRA', 'salary of month actual')}")
    print(f"find_col_idx('Adhoc', 'salary of month actual') = {find_col_idx('Adhoc', 'salary of month actual')}")
    print(f"find_col_idx('Special Allow', 'salary of month actual') = {find_col_idx('Special Allow', 'salary of month actual')}")
    print(f"find_col_idx('Gross Earning', 'salary of month actual') = {find_col_idx('Gross Earning', 'salary of month actual')}")
    
    # Test first data row
    print('\n=== First data row values ===')
    r = 4
    print(f'gross_basic (col {find_col_idx("Basic", "actual salary")}): {ws.cell(r, find_col_idx("Basic", "actual salary")).value}')
    print(f'gross_hra (col {find_col_idx("HRA", "actual salary")}): {ws.cell(r, find_col_idx("HRA", "actual salary")).value}')
    print(f'actual_basic (col {find_col_idx("Basic", "salary of month actual")}): {ws.cell(r, find_col_idx("Basic", "salary of month actual")).value}')
    print(f'actual_hra (col {find_col_idx("HRA", "salary of month actual")}): {ws.cell(r, find_col_idx("HRA", "salary of month actual")).value}')

inspect_sheet('uploads/099f9324-e7ad-48a5-ab01-2aefdd418ba9_base.xlsx')
