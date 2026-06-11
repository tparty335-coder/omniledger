import openpyxl
import sys
sys.stdout.reconfigure(encoding='utf-8')

wb = openpyxl.load_workbook(r'D:\Emaar Land\Multi branch accounting system\نموذج حسابات  - عصام.xlsx', data_only=True)
ws = wb[wb.sheetnames[0]]

# Row 1-14 headers structure
print('=== ROW 1 (Dashboard Header) ===')
for col in range(1, 88):
    v = ws.cell(1, col).value
    if v is not None:
        print(f'  C{col} = {str(v).strip()[:100]}')

print('\n=== ROW 3 (Sub-headers) ===')
for col in range(1, 88):
    v = ws.cell(3, col).value
    if v is not None:
        print(f'  C{col} = {str(v).strip()[:100]}')

print('\n=== ROW 6 ===')
for col in range(1, 88):
    v = ws.cell(6, col).value
    if v is not None:
        print(f'  C{col} = {str(v).strip()[:100]}')

print('\n=== ROW 12 (Section Header) ===')
for col in range(1, 88):
    v = ws.cell(12, col).value
    if v is not None:
        print(f'  C{col} = {str(v).strip()[:100]}')

print('\n=== ROW 14 (Column Headers) ===')
for col in range(1, 88):
    v = ws.cell(14, col).value
    if v is not None:
        print(f'  C{col} = {str(v).strip()[:100]}')

# Weekly income statement structure
print('\n=== ROWS 360-375 (Quarterly/Period sections) ===')
for row in range(360, 376):
    for col in range(1, 50):
        v = ws.cell(row, col).value
        if v is not None:
            print(f'  R{row}:C{col} = {str(v).strip()[:100]}')

print('\n=== ROWS 410-435 ===')
for row in range(410, 436):
    for col in range(1, 50):
        v = ws.cell(row, col).value
        if v is not None:
            print(f'  R{row}:C{col} = {str(v).strip()[:100]}')

# Colors used
print('\n=== CELL COLORS (sample) ===')
for row in [1, 3, 6, 12, 14, 154, 160, 468]:
    for col in range(1, 10):
        cell = ws.cell(row, col)
        if cell.fill and cell.fill.start_color and cell.fill.start_color.rgb:
            rgb = cell.fill.start_color.rgb
            if rgb and rgb != '00000000':
                print(f'  R{row}:C{col} fill={rgb}')
