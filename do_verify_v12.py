import openpyxl, os
from datetime import datetime

today_str = datetime.now().strftime('%m%d')
wb = openpyxl.load_workbook(r'C:\Users\喜阅\Desktop\鑫服务.xlsx')
p = os.path.join(os.getcwd(), 'v12_result.txt')
with open(p, 'w', encoding='utf-8') as f:
    # 1. Check 未完结明细表 colors
    ws = wb['未完结明细表' + today_str]
    color_counts = {'FADBD8': 0, 'F9E79F': 0, 'ABEBC6': 0, 'E8DAEF': 0, 'FFB6C1': 0, '4472C4': 0}
    for r in range(1, min(100, ws.max_row + 1)):
        for c in range(1, ws.max_column + 1):
            cell = ws.cell(r, c)
            if cell.fill and cell.fill.start_color:
                rgb = str(cell.fill.start_color.rgb)
                for ck in color_counts:
                    if ck in rgb:
                        color_counts[ck] += 1
    f.write('WWX colors (first 100 rows):\n')
    for k, v in color_counts.items():
        if v > 0:
            f.write(f'  {k}: {v}\n')

    # Sample rows with colors
    f.write('\nSample detail rows:\n')
    for r in range(2, 55):
        if ws.row_dimensions[r].hidden:
            continue
        col_c = ws.cell(r, 3).value
        col_d = ws.cell(r, 4).value
        if col_c in ['未完结', '未采纳']:
            fill_rgb = str(ws.cell(r, 1).fill.start_color.rgb) if ws.cell(r, 1).fill.start_color else 'none'
            f.write(f'Row{r}: type={col_c} days={col_d} fill={fill_rgb}\n')
            if r > 25:
                break

    # 2. Check 日度公示汇总表
    ds = None
    for s in wb.sheetnames:
        if '日度公示' in s:
            ds = s
            break
    if ds:
        ws2 = wb[ds]
        f.write(f'\n{ds} MaxRow={ws2.max_row} MaxCol={ws2.max_column}\n')
        for r in range(1, min(6, ws2.max_row + 1)):
            vals = [str(ws2.cell(r, c).value)[:60] for c in range(1, ws2.max_column + 1)]
            f.write(f'Row{r}: ' + ' | '.join(vals) + '\n')
        # Check no cell fills
        fills = 0
        for r in range(1, ws2.max_row + 1):
            for c in range(1, ws2.max_column + 1):
                cell = ws2.cell(r, c)
                rgb = str(cell.fill.start_color.rgb) if cell.fill and cell.fill.start_color else '0'
                if rgb not in ['00000000', '0']:
                    fills += 1
        f.write(f'Colored cells: {fills}\n')

print('DONE')