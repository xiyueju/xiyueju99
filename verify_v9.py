import openpyxl

wb = openpyxl.load_workbook(r'C:\Users\喜阅\Desktop\鑫服务.xlsx')
p = r'c:\Users\喜阅\.codefuse\default_project\v9_check.txt'
with open(p, 'w', encoding='utf-8') as f:
    f.write('Sheets: ' + str(wb.sheetnames) + '\n\n')

    # Check 鑫服务分数概览0706
    ws = wb['鑫服务分数概览0706']
    # Count remaining non-pink conditional colors
    other_colors = {}
    pink_count = 0
    for r in range(1, ws.max_row + 1):
        for c in range(1, ws.max_column + 1):
            cell = ws.cell(r, c)
            if cell.fill and cell.fill.start_color and cell.fill.start_color.rgb:
                rgb = str(cell.fill.start_color.rgb)
                if rgb == '00FFB6C1':
                    pink_count += 1
                elif rgb != '00000000' and rgb != '0' and 'FFC0CB' not in rgb and '90EE90' not in rgb and 'FFFFE0' not in rgb:
                    # Skip original header colors (pink/yellow/green from v1)
                    other_colors[rgb] = other_colors.get(rgb, 0) + 1

    f.write(f'FenShuGaiLan FFB6C1 cells: {pink_count}\n')
    f.write(f'Other fill colors: {other_colors}\n')

    # Check legend
    f.write('\nLegend:\n')
    for r in range(40, ws.max_row + 1):
        a_val = ws.cell(r, 1).value
        if a_val:
            f.write(f'Row{r}: {a_val}\n')

    # Check 未完结明细表0706
    ws2 = wb['未完结明细表0706']
    pink2 = 0
    for r in range(1, min(60, ws2.max_row + 1)):
        for c in range(1, ws2.max_column + 1):
            cell = ws2.cell(r, c)
            if cell.fill and cell.fill.start_color and cell.fill.start_color.rgb:
                rgb = str(cell.fill.start_color.rgb)
                if 'FFB6C1' in rgb:
                    pink2 += 1
    f.write(f'\nWWX0706 FFB6C1 cells (first 60 rows): {pink2}\n')

print('DONE')