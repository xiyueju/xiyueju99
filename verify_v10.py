import openpyxl

wb = openpyxl.load_workbook(r'C:\Users\喜阅\Desktop\鑫服务.xlsx')
p = r'c:\Users\喜阅\.codefuse\default_project\v10_check.txt'
with open(p, 'w', encoding='utf-8') as f:
    f.write('Sheets: ' + str(wb.sheetnames) + '\n\n')

    # Check 日度公示汇总表0706
    ws = wb['日度公示汇总表0706']
    f.write('=== 日度公示汇总表0706 ===\n')
    f.write(f'MaxRow={ws.max_row} MaxCol={ws.max_column}\n')
    # Headers
    headers = [str(ws.cell(1, c).value) for c in range(1, ws.max_column + 1)]
    f.write('Headers: ' + ' | '.join(headers) + '\n')
    # First 5 data rows
    for r in range(2, min(8, ws.max_row + 1)):
        vals = [str(ws.cell(r, c).value) for c in range(1, ws.max_column + 1)]
        f.write(f'Row{r}: ' + ' | '.join(vals) + '\n')
    # Last 3 rows
    for r in range(max(ws.max_row - 2, 2), ws.max_row + 1):
        vals = [str(ws.cell(r, c).value) for c in range(1, ws.max_column + 1)]
        f.write(f'Row{r}: ' + ' | '.join(vals) + '\n')

    # Check light blue fills
    light_blue_count = 0
    for r in range(1, ws.max_row + 1):
        for c in range(1, ws.max_column + 1):
            cell = ws.cell(r, c)
            if cell.fill and cell.fill.start_color and 'ADD8E6' in str(cell.fill.start_color.rgb):
                light_blue_count += 1
    f.write(f'\nLight blue cells: {light_blue_count}\n')

    # Check other new sheets for light blue
    for sn in ['鑫服务待执行明细表0706', '未完结明细表0706', '鑫服务分数概览0706']:
        ws2 = wb[sn]
        lb = 0
        for r in range(1, min(50, ws2.max_row + 1)):
            for c in range(1, ws2.max_column + 1):
                cell = ws2.cell(r, c)
                if cell.fill and cell.fill.start_color and 'ADD8E6' in str(cell.fill.start_color.rgb):
                    lb += 1
        f.write(f'{sn}: {lb} light blue cells (first 50 rows)\n')

    # Check legend in 分数概览
    ws3 = wb['鑫服务分数概览0706']
    f.write('\nLegend:\n')
    for r in range(40, ws3.max_row + 1):
        a_val = ws3.cell(r, 1).value
        if a_val:
            f.write(f'Row{r}: {a_val}\n')

print('DONE')