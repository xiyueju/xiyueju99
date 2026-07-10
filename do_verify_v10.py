import openpyxl, os

wb = openpyxl.load_workbook(r'C:\Users\喜阅\Desktop\鑫服务.xlsx')
p = os.path.join(os.getcwd(), 'v10_result.txt')
with open(p, 'w', encoding='utf-8') as f:
    f.write('Sheets: ' + str(wb.sheetnames) + '\n\n')

    # Find the daily summary sheet
    daily_name = None
    for s in wb.sheetnames:
        if '日度公示' in s:
            daily_name = s
            break

    if daily_name:
        ws = wb[daily_name]
        f.write(f'Sheet: {daily_name}\n')
        f.write(f'MaxRow={ws.max_row} MaxCol={ws.max_column}\n')
        headers = [str(ws.cell(1, c).value) for c in range(1, ws.max_column + 1)]
        f.write('Headers: ' + ' | '.join(headers) + '\n')
        for r in range(2, min(8, ws.max_row + 1)):
            vals = [str(ws.cell(r, c).value) for c in range(1, ws.max_column + 1)]
            f.write(f'Row{r}: ' + ' | '.join(vals) + '\n')
        # Last 3
        for r in range(max(ws.max_row - 2, 2), ws.max_row + 1):
            vals = [str(ws.cell(r, c).value) for c in range(1, ws.max_column + 1)]
            f.write(f'Row{r}: ' + ' | '.join(vals) + '\n')

        # Light blue count
        lb = sum(1 for r in range(1, ws.max_row+1) for c in range(1, ws.max_column+1)
                 if ws.cell(r,c).fill and ws.cell(r,c).fill.start_color and 'ADD8E6' in str(ws.cell(r,c).fill.start_color.rgb))
        f.write(f'\nLight blue cells: {lb}\n')
    else:
        f.write('日度公示 sheet NOT FOUND!\n')
        f.write('Available: ' + str(wb.sheetnames) + '\n')

    # Check light blue in other sheets
    for sn in wb.sheetnames:
        if '0706' in sn:
            ws2 = wb[sn]
            lb = sum(1 for r in range(1, min(30, ws2.max_row+1)) for c in range(1, ws2.max_column+1)
                     if ws2.cell(r,c).fill and ws2.cell(r,c).fill.start_color and 'ADD8E6' in str(ws2.cell(r,c).fill.start_color.rgb))
            f.write(f'{sn}: {lb} light blue (first 30 rows)\n')

assert os.path.exists(p), f'File not found: {p}'