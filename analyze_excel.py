import openpyxl
import os

# Load with formulas (not data_only)
wb = openpyxl.load_workbook(r'C:\Users\喜阅\Desktop\鑫服务.xlsx')
outpath = r'C:\Users\喜阅\Desktop\excel_detail.txt'

with open(outpath, 'w', encoding='utf-8') as f:
    for name in wb.sheetnames:
        ws = wb[name]
        f.write(f'\n=== Sheet: {name} === Rows: {ws.max_row}, Cols: {ws.max_column}\n')
        f.write(f'Merged cells: {ws.merged_cells.ranges}\n')
        
        # Print all rows
        for r in range(1, ws.max_row + 1):
            row_data = []
            for c in range(1, ws.max_column + 1):
                cell = ws.cell(r, c)
                val = cell.value
                fmt = cell.number_format
                fill_color = cell.fill.start_color.rgb if cell.fill.start_color else None
                row_data.append(f'{cell.coordinate}[v={val},fmt={fmt},fill={fill_color}]')
            f.write(' | '.join(row_data) + '\n')

print('Done')