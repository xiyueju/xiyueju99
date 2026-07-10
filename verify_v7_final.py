import openpyxl

wb = openpyxl.load_workbook(r'C:\Users\喜阅\Desktop\鑫服务_modified_v7.xlsx')
p = r'c:\Users\喜阅\.codefuse\default_project\v7_final_check.txt'
with open(p, 'w', encoding='utf-8') as f:
    # 1. Check sheet names
    f.write('Sheets: ' + str(wb.sheetnames) + '\n\n')

    # 2. Check 未完结明细表 first 3 summary rows
    ws = wb['未完结明细表']
    f.write('=== WWX Summary (first 3) ===\n')
    count = 0
    for r in range(2, ws.max_row + 1):
        if ws.cell(r, 3).value == '汇总':
            f.write(f'Row{r}: A={ws.cell(r,1).value} B={ws.cell(r,2).value}\n')
            r2 = r + 1
            f.write(f'Row{r2}: A={ws.cell(r2,1).value} B={ws.cell(r2,2).value}\n')
            count += 1
            if count >= 3:
                break

    # 3. Check legend in 新服务分数概览
    ws2 = wb['新服务分数概览']
    f.write(f'\n=== 新Service Legend (row 42-63) ===\n')
    for r in range(42, 64):
        a_val = ws2.cell(r, 1).value
        b_fill = ws2.cell(r, 2).fill.start_color.rgb if ws2.cell(r, 2).fill.start_color and ws2.cell(r, 2).fill.start_color.rgb != '00000000' else '-'
        if a_val is not None:
            f.write(f'Row{r}: {a_val}  [B_fill={b_fill}]\n')

print('DONE')