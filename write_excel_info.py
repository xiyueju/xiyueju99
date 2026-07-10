import openpyxl
import os

wb = openpyxl.load_workbook(r'C:\Users\喜阅\Desktop\鑫服务.xlsx', data_only=True)
outpath = r'C:\Users\喜阅\Desktop\excel_info.txt'
with open(outpath, 'w', encoding='utf-8') as f:
    f.write(str(wb.sheetnames) + '\n\n')
    for name in wb.sheetnames:
        ws = wb[name]
        f.write(f'Sheet: {name}, Rows: {ws.max_row}, Cols: {ws.max_column}\n')
        for r in range(1, min(8, ws.max_row+1)):
            row_data = []
            for c in range(1, ws.max_column+1):
                cell = ws.cell(r, c)
                row_data.append(f'{cell.coordinate}={cell.value}')
            f.write(' | '.join(row_data) + '\n')
        f.write('\n')

print('Done')