import openpyxl

wb = openpyxl.load_workbook(r'C:\Users\喜阅\Desktop\鑫服务_modified_v6.xlsx')
p = r'c:\Users\喜阅\.codefuse\default_project\verify_v6.txt'
with open(p, 'w', encoding='utf-8') as f:
    # 1. Check 未完结明细表 summary rows
    ws = wb['未完结明细表']
    f.write('=== 未完结明细表 Summary Rows ===\n')
    for r in range(2, ws.max_row + 1):
        col_c = ws.cell(r, 3).value
        if col_c == '汇总':
            a_val = ws.cell(r, 1).value
            b_val = ws.cell(r, 2).value
            f.write(f'Row{r}: A={a_val} B={b_val}\n')

    # 2. Check 鑫服务分数总览-面板 new column
    ws2 = wb['鑫服务分数总览-面板']
    f.write(f'\n=== Panel MaxCol={ws2.max_column} ===\n')
    # Print headers
    for c in range(1, ws2.max_column + 1):
        f.write(f'Col{c}: r1={ws2.cell(1,c).value} r2={ws2.cell(2,c).value}\n')

    # Print data rows with key columns
    f.write('\n=== Key Data (E=水位分, J=预期完结率, O=中立客观分, S=预期中立客观完结率, T=执行率, U=新服务时机预期水位分) ===\n')
    for r in range(3, min(12, ws2.max_row + 1)):
        e_val = ws2.cell(r, 5).value
        e_fill = ws2.cell(r, 5).fill.start_color.rgb if ws2.cell(r, 5).fill.start_color else 'none'
        j_val = ws2.cell(r, 10).value
        o_val = ws2.cell(r, 15).value
        o_fill = ws2.cell(r, 15).fill.start_color.rgb if ws2.cell(r, 15).fill.start_color else 'none'
        s_val = ws2.cell(r, 19).value
        t_val = ws2.cell(r, 20).value
        u_val = ws2.cell(r, 21).value
        u_fill = ws2.cell(r, 21).fill.start_color.rgb if ws2.cell(r, 21).fill.start_color else 'none'
        f.write(f'Row{r}: E={e_val}(fill={e_fill}) J={j_val} O={o_val}(fill={o_fill}) S={s_val} T={t_val} U={u_val}(fill={u_fill})\n')

print('DONE')