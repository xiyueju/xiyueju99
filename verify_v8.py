import openpyxl

wb = openpyxl.load_workbook(r'C:\Users\喜阅\Desktop\鑫服务.xlsx')
p = r'c:\Users\喜阅\.codefuse\default_project\v8_check.txt'
with open(p, 'w', encoding='utf-8') as f:
    f.write('Sheets: ' + str(wb.sheetnames) + '\n\n')

    # Check the overview sheet (with date suffix)
    overview_name = None
    for s in wb.sheetnames:
        if '分数概览' in s:
            overview_name = s
            break

    if overview_name:
        ws = wb[overview_name]
        f.write(f'Overview sheet: {overview_name}\n')

        # Check that no FFB6C1 (pink) fills remain
        pink_count = 0
        red_count = 0
        for r in range(1, ws.max_row + 1):
            for c in range(1, ws.max_column + 1):
                cell = ws.cell(r, c)
                if cell.fill and cell.fill.start_color and cell.fill.start_color.rgb:
                    rgb = str(cell.fill.start_color.rgb)
                    if 'FFB6C1' in rgb:
                        pink_count += 1
                    if 'FADBD8' in rgb:
                        red_count += 1

        f.write(f'Pink (FFB6C1) cells remaining: {pink_count}\n')
        f.write(f'Light red (FADBD8) cells: {red_count}\n')

        # Check legend
        f.write('\nLegend rows:\n')
        for r in range(40, ws.max_row + 1):
            a_val = ws.cell(r, 1).value
            if a_val:
                f.write(f'Row{r}: {a_val}\n')

    # Also verify other sheets still exist
    f.write('\nAll sheet names:\n')
    for s in wb.sheetnames:
        f.write(f'  {s}\n')

print('DONE')