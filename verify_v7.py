import openpyxl

wb = openpyxl.load_workbook(r'C:\Users\喜阅\Desktop\鑫服务_modified_v7.xlsx')
p = r'c:\Users\喜阅\.codefuse\default_project\verify_v7_full.txt'
with open(p, 'w', encoding='utf-8') as f:
    # 1. Check 未完结明细表 summary rows
    ws = wb['未完结明细表']
    f.write('=== WWX Summary Rows ===\n')
    for r in range(2, ws.max_row + 1):
        col_c = ws.cell(r, 3).value
        if col_c == '汇总':
            a_val = ws.cell(r, 1).value
            b_val = ws.cell(r, 2).value
            f.write(f'Row{r}: A={a_val} B={b_val}\n')
            # Also check row+1
            r2 = r + 1
            b2 = ws.cell(r2, 2).value
            f.write(f'Row{r2}: A={ws.cell(r2,1).value} B={b2}\n')

    # 2. Check sheets exist
    f.write('\n=== Sheet Names ===\n')
    f.write(str(wb.sheetnames) + '\n')

    # 3. Check 新服务分数概览 - legend and marked cells
    ws2 = wb['新服务分数概览']
    if ws2:
        f.write(f'\n=== 新Service MaxRow={ws2.max_row} ===\n')
        # Legend rows
        for r in range(40, ws2.max_row + 1):
            a_val = ws2.cell(r, 1).value
            b_fill = ws2.cell(r, 2).fill.start_color.rgb if ws2.cell(r, 2).fill.start_color else 'none'
            if a_val or b_fill != '00000000':
                f.write(f'Row{r}: A={a_val} B_fill={b_fill}\n')

        # Check K11 completions rate pink marks
        f.write('\n=== 完结率(K列) 标记浅粉色的行 ===\n')
        for r in range(3, ws2.max_row + 1):
            k_fill = ws2.cell(r, 11).fill.start_color.rgb if ws2.cell(r, 11).fill.start_color else 'none'
            k_val = ws2.cell(r, 11).value
            name = ws2.cell(r, 4).value
            if k_fill and 'FFB6C1' in str(k_fill):
                f.write(f'Row{r}: {name} 完结率={k_val}\n')

        # Check L12 adoption rate pink marks
        f.write('\n=== 要点平均采纳率(L列) 标记浅粉色的行 (first 10) ===\n')
        cnt = 0
        for r in range(3, ws2.max_row + 1):
            l_fill = ws2.cell(r, 12).fill.start_color.rgb if ws2.cell(r, 12).fill.start_color else 'none'
            l_val = ws2.cell(r, 12).value
            name = ws2.cell(r, 4).value
            if l_fill and 'FFB6C1' in str(l_fill):
                f.write(f'Row{r}: {name} 采纳率={l_val}\n')
                cnt += 1
                if cnt >= 10:
                    break

print('DONE')