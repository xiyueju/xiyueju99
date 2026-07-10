import openpyxl, os, shutil
from datetime import datetime

today_str = datetime.now().strftime('%m%d')

src = r'C:\Users\喜阅\Desktop\鑫服务_temp.xlsx'
dst = r'C:\Users\喜阅\Desktop\鑫服务.xlsx'

# Try to load from temp if original is locked
if os.path.exists(src):
    load_path = src
    print('Loading from temp file')
else:
    load_path = dst
    print('Loading from original file')

wb = openpyxl.load_workbook(load_path)
p = os.path.join(r'c:\Users\喜阅\.codefuse\default_project', 'v11_result.txt')
with open(p, 'w', encoding='utf-8') as f:
    f.write('Sheets: ' + str(wb.sheetnames) + '\n\n')
    for s in wb.sheetnames:
        ws = wb[s]
        tc = ws.sheet_properties.tabColor
        f.write(s + ' tabColor=' + str(tc) + '\n')
    f.write('\n')
    ds = None
    for s in wb.sheetnames:
        if '日度公示' in s:
            ds = s
            break
    if ds:
        ws = wb[ds]
        f.write(ds + ' MaxRow=' + str(ws.max_row) + '\n')
        for r in range(1, min(6, ws.max_row+1)):
            vals = [str(ws.cell(r,c).value) for c in range(1, ws.max_column+1)]
            f.write('Row' + str(r) + ': ' + ' | '.join(vals) + '\n')
        fills = 0
        for r in range(1, ws.max_row+1):
            for c in range(1, ws.max_column+1):
                cell = ws.cell(r,c)
                rgb = str(cell.fill.start_color.rgb) if cell.fill and cell.fill.start_color else '0'
                if rgb not in ['00000000', '0']:
                    fills += 1
        f.write('Colored cells in daily: ' + str(fills) + '\n')
    else:
        f.write('NO daily summary sheet found\n')
    f.write('\n')
    gl_name = '鑫服务分数概览' + today_str
    if gl_name in wb.sheetnames:
        ws2 = wb[gl_name]
        pink = 0
        for r in range(1, 30):
            for c in range(1, ws2.max_column+1):
                cell = ws2.cell(r,c)
                rgb = str(cell.fill.start_color.rgb) if cell.fill and cell.fill.start_color else '0'
                if 'FFB6C1' in rgb:
                    pink += 1
        f.write(gl_name + ' pink cells (first 30 rows): ' + str(pink) + '\n')
        # Check legend
        for r in range(40, ws2.max_row+1):
            a_val = ws2.cell(r,1).value
            if a_val:
                f.write('Legend Row' + str(r) + ': ' + str(a_val) + '\n')

print('Wrote to', p, 'size', os.path.getsize(p))