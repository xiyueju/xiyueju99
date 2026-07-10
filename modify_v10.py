import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from datetime import datetime
import re

src = r'C:\Users\喜阅\Desktop\鑫服务.xlsx'
dst = r'C:\Users\喜阅\Desktop\鑫服务.xlsx'

wb = openpyxl.load_workbook(src)

today_str = datetime.now().strftime('%m%d')  # 0706
today_full = datetime.now().strftime('%Y-%m-%d')

LIGHT_BLUE_FILL = PatternFill(start_color='ADD8E6', end_color='ADD8E6', fill_type='solid')

# Colors to replace
COLORS_TO_REPLACE = ['FFB6C1', 'FADBD8', 'F9E79F', 'ABEBC6', 'FFC0CB', 'FFFFE0', '90EE90',
                     'E8DAEF', 'FADBD8']

# ============================================================
# Task 1: Create 日度公示汇总表0706
# ============================================================

# First, extract all summary data from 未完结明细表0706
ws_wwx = wb['未完结明细表' + today_str]

financier_data = []

for r in range(2, ws_wwx.max_row + 1):
    col_c = ws_wwx.cell(r, 3).value
    if col_c == '汇总':
        col_a = ws_wwx.cell(r, 1).value  # 理财师名
        col_b = str(ws_wwx.cell(r, 2).value)  # "未完结X条 | 本月逾期Y条 | 未完结可做功Z条 | 未采纳W条"
        col_d = ws_wwx.cell(r, 4).value  # 未过期待完结总数
        col_e = ws_wwx.cell(r, 5).value  # 预期完结率
        col_f = ws_wwx.cell(r, 6).value  # 未逾期未执行数

        if not col_a:
            continue

        name = str(col_a)

        # Parse summary text
        ww_match = re.search(r'未完结(\d+)条', col_b)
        byq_match = re.search(r'本月逾期(\d+)条', col_b)
        wwxg_match = re.search(r'未完结可做功(\d+)条', col_b)
        wcn_match = re.search(r'未采纳(\d+)条', col_b)

        ww_count = int(ww_match.group(1)) if ww_match else 0
        byq_count = int(byq_match.group(1)) if byq_match else 0
        wwxg_count = int(wwxg_match.group(1)) if wwxg_match else 0
        wcn_count = int(wcn_match.group(1)) if wcn_match else 0

        # Get Row2 info
        row2_r = r + 1
        row2_b = str(ws_wwx.cell(row2_r, 2).value) if ws_wwx.cell(row2_r, 2).value else ''
        yq_match = re.search(r'今天\+未来3日将逾期:\s*(\d+)', row2_b)
        dq_match = re.search(r'今天到期:\s*(\d+)', row2_b)

        yq_count = int(yq_match.group(1)) if yq_match else 0
        dq_count = int(dq_match.group(1)) if dq_match else 0

        # 未过期待完结总数 (col D of summary row)
        wwq_count = col_d if col_d is not None else ''
        # 预期完结率 (col E)
        yq_wcl = col_e if col_e else ''
        # 未逾期未执行数 (col F)
        wyq_wzx = col_f if col_f is not None else ''

        financier_data.append({
            'name': name,
            'ww_count': ww_count,
            'byq_count': byq_count,
            'wwxg_count': wwxg_count,
            'wcn_count': wcn_count,
            'yq_count': yq_count,
            'dq_count': dq_count,
            'wwq_count': wwq_count,
            'yq_wcl': yq_wcl,
            'wyq_wzx': wyq_wzx,
        })

# Sort by 未完结可做功 descending
financier_data.sort(key=lambda x: x['wwxg_count'], reverse=True)

# Create new sheet
ws_new = wb.create_sheet('日度公示汇总表' + today_str)

# Header style
header_font = Font(name='微软雅黑', size=11, bold=True)
header_fill = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
header_font_white = Font(name='微软雅黑', size=11, bold=True, color='FFFFFF')
thin_border = Border(
    left=Side(style='thin'),
    right=Side(style='thin'),
    top=Side(style='thin'),
    bottom=Side(style='thin')
)

# Write headers
headers = [
    '序号', '理财师', '日期',
    '未完结', '本月逾期', '未完结可做功', '未采纳',
    '今天+未来3日将逾期', '今天到期',
    '未过期待完结总数', '预期完结率', '未逾期未执行数'
]

for c, h in enumerate(headers, 1):
    cell = ws_new.cell(1, c)
    cell.value = h
    cell.font = header_font_white
    cell.fill = header_fill
    cell.alignment = Alignment(horizontal='center', vertical='center')
    cell.border = thin_border

# Write data
for i, data in enumerate(financier_data, 1):
    r = i + 1
    row_data = [
        i,
        data['name'],
        today_full,
        data['ww_count'],
        data['byq_count'],
        data['wwxg_count'],
        data['wcn_count'],
        data['yq_count'],
        data['dq_count'],
        data['wwq_count'],
        data['yq_wcl'],
        data['wyq_wzx'],
    ]
    for c, val in enumerate(row_data, 1):
        cell = ws_new.cell(r, c)
        cell.value = val
        cell.border = thin_border
        cell.alignment = Alignment(horizontal='center', vertical='center')
        cell.font = Font(name='微软雅黑', size=10)

        # Apply light blue to key columns if they have values
        if c in [4, 5, 6, 7, 8, 9, 10, 11, 12] and val is not None and val != '' and val != 0:
            cell.fill = LIGHT_BLUE_FILL

# Adjust column widths
col_widths = [6, 12, 12, 8, 10, 14, 8, 18, 10, 16, 12, 14]
for i, w in enumerate(col_widths, 1):
    ws_new.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w

print(f'Task 1 done: created 日度公示汇总表{today_str} with {len(financier_data)} rows')

# ============================================================
# Task 2: Change ALL marked cells in newly generated sheets to 浅蓝色
# ============================================================
new_sheets = [
    '鑫服务待执行明细表' + today_str,
    '未完结明细表' + today_str,
    '鑫服务分数概览' + today_str,
    '日度公示汇总表' + today_str,
]

total_changed = 0
for sheet_name in new_sheets:
    if sheet_name not in wb.sheetnames:
        print(f'Skip: {sheet_name} not found')
        continue

    ws = wb[sheet_name]
    changed = 0
    for r in range(1, ws.max_row + 1):
        for c in range(1, ws.max_column + 1):
            cell = ws.cell(r, c)
            if cell.fill and cell.fill.start_color and cell.fill.start_color.rgb:
                rgb = str(cell.fill.start_color.rgb)
                if rgb != '00000000' and rgb != '0':
                    # Check if it's a conditional/colored fill (not header-specific)
                    # Replace all non-default fills
                    cell.fill = LIGHT_BLUE_FILL
                    changed += 1

    total_changed += changed
    print(f'{sheet_name}: changed {changed} cells')

print(f'Task 2 done: total {total_changed} cells changed to light blue')

# ============================================================
# Update legend in 鑫服务分数概览0706
# ============================================================
ws_fsgl = wb['鑫服务分数概览' + today_str]
for r in range(1, ws_fsgl.max_row + 1):
    a_val = ws_fsgl.cell(r, 1).value
    if a_val:
        a_str = str(a_val)
        updated = a_str.replace('浅粉色', '浅蓝色')
        if a_str != updated:
            ws_fsgl.cell(r, 1).value = updated

print('Task 3 done: updated legend text')

# ============================================================
# Save
# ============================================================
try:
    wb.save(dst)
    print(f'Saved to {dst}')
except PermissionError:
    alt = r'C:\Users\喜阅\Desktop\鑫服务_temp.xlsx'
    wb.save(alt)
    print(f'PERMISSION ERROR. Saved to {alt}')
except Exception as e:
    print(f'Error: {e}')