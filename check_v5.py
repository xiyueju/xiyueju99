import openpyxl, os

wb = openpyxl.load_workbook(r'C:\Users\喜阅\Desktop\鑫服务_modified_v5.xlsx')
p = r'c:\Users\喜阅\.codefuse\default_project\v5_info.txt'
with open(p, 'w', encoding='utf-8') as f:
    f.write('Sheets: ' + str(wb.sheetnames) + '\n')

    ws = wb['鑫服务分数总览-面板']
    f.write('Panel MaxRow=' + str(ws.max_row) + ' MaxCol=' + str(ws.max_column) + '\n')
    for c in range(1, ws.max_column+1):
        r1v = ws.cell(1,c).value
        r2v = ws.cell(2,c).value
        f.write('Col' + str(c) + ': r1=' + str(r1v) + ' r2=' + str(r2v) + '\n')
    for r in range(3, min(8, ws.max_row+1)):
        vals = [str(ws.cell(r,c).value) for c in range(1, ws.max_column+1)]
        f.write('Row' + str(r) + ': ' + chr(9).join(vals) + '\n')

    ws2 = wb['未完结明细表']
    f.write('\nWWX MaxRow=' + str(ws2.max_row) + ' MaxCol=' + str(ws2.max_column) + '\n')
    for r in range(1, min(25, ws2.max_row+1)):
        vals = [str(ws2.cell(r,c).value) for c in range(1, ws2.max_column+1)]
        f.write('Row' + str(r) + ': ' + chr(9).join(vals) + '\n')

print('File size:', os.path.getsize(p))