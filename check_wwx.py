import openpyxl

wb = openpyxl.load_workbook(r'C:\Users\喜阅\Desktop\鑫服务_modified_v5.xlsx')
ws = wb['未完结明细表']
p = r'c:\Users\喜阅\.codefuse\default_project\wwx_info.txt'
with open(p, 'w', encoding='utf-8') as f:
    f.write('MaxRow=' + str(ws.max_row) + ' MaxCol=' + str(ws.max_column) + '\n')
    # Find summary rows - look for rows with '未完结' in col B that also have summary info
    for r in range(1, ws.max_row + 1):
        a_val = str(ws.cell(r, 1).value) if ws.cell(r, 1).value else ''
        b_val = str(ws.cell(r, 2).value) if ws.cell(r, 2).value else ''
        # Summary rows have text like "未完结X条" or "未采纳Y条" in col B
        if '未完结' in b_val or '未采纳' in b_val or '本月逾期' in b_val or '未过期待完结' in b_val or '今天' in b_val:
            vals = [str(ws.cell(r,c).value) for c in range(1, ws.max_column+1)]
            f.write('Row' + str(r) + ' [SUMMARY]: ' + chr(9).join(vals) + '\n')

    # Also print rows where 类型 column has special text (summary rows often have empty 类型)
    f.write('\n--- All rows with special col C values ---\n')
    for r in range(1, ws.max_row + 1):
        c_val = ws.cell(r, 3).value
        if c_val is not None and c_val != '未完结' and c_val != '未采纳' and c_val != '类型':
            vals = [str(ws.cell(r, c).value) for c in range(1, ws.max_column + 1)]
            f.write('Row' + str(r) + ': ' + chr(9).join(vals) + '\n')

    # Print first few summary-like rows (where col B has Chinese text)
    f.write('\n--- Rows with text in col B ---\n')
    count = 0
    for r in range(2, ws.max_row + 1):
        b_val = ws.cell(r, 2).value
        if b_val is not None and not str(b_val).startswith('AH') and not str(b_val).startswith('BR') and not str(b_val).startswith('5P') and not str(b_val).startswith('BN') and not str(b_val).startswith('6E') and not str(b_val).startswith('1C') and not str(b_val).startswith('2K') and not str(b_val).startswith('8Y'):
            vals = [str(ws.cell(r, c).value) for c in range(1, ws.max_column + 1)]
            f.write('Row' + str(r) + ': ' + chr(9).join(vals) + '\n')
            count += 1
            if count > 40:
                break
print('DONE')