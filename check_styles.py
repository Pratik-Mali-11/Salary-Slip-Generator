import openpyxl

wb = openpyxl.load_workbook('final.xlsx')
ws = wb.active

for r in range(15, 23):
    row_cells = []
    for c in range(1, 7):
        cell = ws.cell(r, c)
        val = cell.value
        num_fmt = cell.number_format
        font_color = cell.font.color.value if cell.font and cell.font.color else None
        font_name = cell.font.name if cell.font else None
        font_size = cell.font.size if cell.font else None
        row_cells.append(f"Col {c} ({openpyxl.utils.get_column_letter(c)}{r}): val={val}, fmt={num_fmt}, color={font_color}, font={font_name}, size={font_size}")
    print(f"Row {r}:")
    for cell_info in row_cells:
        print("  ", cell_info)
