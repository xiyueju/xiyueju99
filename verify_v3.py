import openpyxl
import os

d = os.environ['USERPROFILE'] + '\\Desktop'
wb = openpyxl.load_workbook(os.path.join(d, '鑫服务_modified_v3.xlsx'), data_only=True)
ws = wb.worksheets[5]

out = os.path.join(d, 'vv3_check.txt')
with open(out, 'w', encoding='utf-8') as f:
    f.write(f'Rows={ws.max_row} Cols={ws.max_column}\n')
    for c in range(1, ws.max_column + 1):
        f.write(f'H{c}={ws.cell(1,c).value}\n')
    for r in range(2, min(8, ws.max_row + 1)):
        vals = [str(ws.cell(r, c).value) for c in range(1, ws.max_column + 1)]
        f.write(f'R{r}={",".join(vals)}\n')
    for r in range(2, ws.max_row + 1):
        if ws.cell(r, 3).value == '汇总':
            vals = [str(ws.cell(r, c).value) for c in range(1, ws.max_column + 1)]
            f.write(f'SUM_R{r}={",".join(vals)}\n')
            vals2 = [str(ws.cell(r+1, c).value) for c in range(1, ws.max_column + 1)]
            f.write(f'SUM_R{r+1}={",".join(vals2)}\n')
            break

print(f'Written to {out}')