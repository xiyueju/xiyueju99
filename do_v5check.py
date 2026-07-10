import openpyxl
import os

d = os.environ['USERPROFILE'] + '\\Desktop'
wb = openpyxl.load_workbook(os.path.join(d, '鑫服务_modified_v5.xlsx'), data_only=True)
ws = wb.worksheets[5]
total = ws.max_row
hidden = sum(1 for r in range(2, ws.max_row + 1) if ws.row_dimensions[r].hidden)

for r in range(2, ws.max_row + 1):
    if ws.cell(r, 3).value == '汇总':
        n = ws.cell(r, 1).value
        r1 = [ws.cell(r, c).value for c in range(1, 7)]
        r2 = [ws.cell(r + 1, c).value for c in range(1, 7)]
        break

with open('v5check.txt', 'w', encoding='utf-8') as f:
    f.write(f'rows={total} hidden={hidden}\n')
    f.write(f'name={n}\n')
    f.write(f'summary1={r1}\n')
    f.write(f'summary2={r2}\n')