import openpyxl
import os

filepath = r'C:\Users\喜阅\Desktop\鑫服务_modified.xlsx'
wb = openpyxl.load_workbook(filepath, data_only=True)
outpath = r'C:\Users\喜阅\Desktop\verify_result.txt'

with open(outpath, 'w', encoding='utf-8') as f:
    f.write(f'Sheets: {wb.sheetnames}\n\n')
    
    # Verify 主面板sheet
    ws = wb['鑫服务分数总览-面板']
    f.write(f'=== 鑫服务分数总览-面板: {ws.max_row} rows, {ws.max_column} cols ===\n')
    
    # Row 1 group headers
    r1 = [ws.cell(1, c).value for c in range(1, ws.max_column+1)]
    f.write(f'Row1: {r1}\n')
    
    # Row 2 column headers  
    r2 = [ws.cell(2, c).value for c in range(1, ws.max_column+1)]
    f.write(f'Row2: {r2}\n')
    
    # Row 2 fills
    r2_fills = []
    for c in range(1, ws.max_column+1):
        cell = ws.cell(2, c)
        fill = cell.fill.start_color.rgb if cell.fill and cell.fill.start_color else 'none'
        r2_fills.append(f'Col{c}={fill}')
    f.write(f'Row2 fills: {r2_fills}\n')
    
    # Sample data row 3
    r3 = []
    for c in range(1, ws.max_column+1):
        cell = ws.cell(3, c)
        r3.append(f'{cell.value}(fmt={cell.number_format})')
    f.write(f'Row3: {r3}\n')
    
    # Check E col format
    f.write(f'\nE column (水位分) format check (rows 3-7):\n')
    for r in range(3, 8):
        cell = ws.cell(r, 5)
        f.write(f'  E{r}: val={cell.value}, fmt={cell.number_format}\n')
    
    # Check new columns for first few data rows
    f.write(f'\nNew columns check (rows 3-7):\n')
    for r in range(3, 8):
        name = ws.cell(r, 4).value
        col9 = ws.cell(r, 9).value   # 鑫服务时机未过期待完结总数
        col10 = ws.cell(r, 10).value  # 鑫服务时机预期完结率
        col13 = ws.cell(r, 13).value  # 未过期待采纳总数
        col14 = ws.cell(r, 14).value  # 鑫服务时机预期采纳率
        col18 = ws.cell(r, 18).value  # 中立客观未逾期未执行数
        col19 = ws.cell(r, 19).value  # 预期中立客观完结率
        col20 = ws.cell(r, 20).value  # 执行率
        f.write(f'  {name}: col9={col9}, col10={col10}, col13={col13}, col14={col14}, col18={col18}, col19={col19}, col20={col20}\n')
    
    # Check new sheets
    for sname in ['鑫服务待执行明细表', '未完结明细表']:
        ws2 = wb[sname]
        f.write(f'\n=== {sname}: {ws2.max_row} rows, {ws2.max_column} cols ===\n')
        h = [ws2.cell(1, c).value for c in range(1, ws2.max_column+1)]
        f.write(f'Headers: {h}\n')
        # First 3 data rows
        for r in range(2, min(5, ws2.max_row+1)):
            vals = [ws2.cell(r, c).value for c in range(1, ws2.max_column+1)]
            f.write(f'Row{r}: {vals}\n')

print('Done')