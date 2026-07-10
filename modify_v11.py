import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from datetime import datetime
import re

src = r'C:\Users\喜阅\Desktop\鑫服务.xlsx'
dst = r'C:\Users\喜阅\Desktop\鑫服务.xlsx'

wb = openpyxl.load_workbook(src)

today_str = datetime.now().strftime('%m%d')  # 0706
today_full = datetime.now().strftime('%Y-%m-%d')

LIGHT_PINK_FILL = PatternFill(start_color='FFB6C1', end_color='FFB6C1', fill_type='solid')
LIGHT_BLUE_TAB = 'ADD8E6'  # For sheet tab color

# ============================================================
# Task 1: Restore cell fills - change ADD8E6 (light blue) back to FFB6C1 (pink)
# Only for existing new sheets (not the daily summary which we'll recreate)
# ============================================================
sheets_to_restore = [
    '鑫服务待执行明细表' + today_str,
    '未完结明细表' + today_str,
    '鑫服务分数概览' + today_str,
]

total_restored = 0
for sn in sheets_to_restore:
    if sn not in wb.sheetnames:
        continue
    ws = wb[sn]
    count = 0
    for r in range(1, ws.max_row + 1):
        for c in range(1, ws.max_column + 1):
            cell = ws.cell(r, c)
            if cell.fill and cell.fill.start_color:
                rgb = str(cell.fill.start_color.rgb)
                if 'ADD8E6' in rgb:
                    cell.fill = LIGHT_PINK_FILL
                    count += 1
    total_restored += count

# Fix legend text back to 浅粉色
ws_fsgl = wb['鑫服务分数概览' + today_str]
for r in range(1, ws_fsgl.max_row + 1):
    a_val = ws_fsgl.cell(r, 1).value
    if a_val:
        a_str = str(a_val)
        if '浅蓝色' in a_str:
            ws_fsgl.cell(r, 1).value = a_str.replace('浅蓝色', '浅粉色')

print(f'Task 1 done: restored {total_restored} cells back to pink')

# ============================================================
# Task 2: Delete existing 日度公示汇总表 and recreate with text-only
# ============================================================
old_name = '日度公示汇总表' + today_str
if old_name in wb.sheetnames:
    del wb[old_name]
    print(f'Deleted old: {old_name}')

# Extract summary data from 未完结明细表0706
ws_wwx = wb['未完结明细表' + today_str]

financier_data = []
for r in range(2, ws_wwx.max_row + 1):
    col_c = ws_wwx.cell(r, 3).value
    if col_c == '汇总':
        col_a = ws_wwx.cell(r, 1).value
        col_b = str(ws_wwx.cell(r, 2).value) if ws_wwx.cell(r, 2).value else ''
        col_d = ws_wwx.cell(r, 4).value
        col_e = ws_wwx.cell(r, 5).value
        col_f = ws_wwx.cell(r, 6).value

        if not col_a:
            continue

        name = str(col_a)

        # Parse: "未完结X条 | 本月逾期Y条 | 未完结可做功Z条 | 未采纳W条"
        ww = int(re.search(r'未完结(\d+)条', col_b).group(1)) if re.search(r'未完结(\d+)条', col_b) else 0
        byq = int(re.search(r'本月逾期(\d+)条', col_b).group(1)) if re.search(r'本月逾期(\d+)条', col_b) else 0
        wwxg = int(re.search(r'未完结可做功(\d+)条', col_b).group(1)) if re.search(r'未完结可做功(\d+)条', col_b) else 0
        wcn = int(re.search(r'未采纳(\d+)条', col_b).group(1)) if re.search(r'未采纳(\d+)条', col_b) else 0

        # Row2: "今天+未来3日将逾期: X" ... "今天到期: Z"
        row2_b = str(ws_wwx.cell(r + 1, 2).value) if ws_wwx.cell(r + 1, 2).value else ''
        yq3 = int(re.search(r'今天\+未来3日将逾期:\s*(\d+)', row2_b).group(1)) if re.search(r'今天\+未来3日将逾期:\s*(\d+)', row2_b) else 0
        dq = int(re.search(r'今天到期:\s*(\d+)', row2_b).group(1)) if re.search(r'今天到期:\s*(\d+)', row2_b) else 0

        wwq = col_d if col_d is not None else ''
        yq_wcl = col_e if col_e else ''
        wyq_wzx = col_f if col_f is not None else ''

        financier_data.append({
            'name': name,
            'ww': ww,
            'byq': byq,
            'wwxg': wwxg,
            'wcn': wcn,
            'yq3': yq3,
            'dq': dq,
            'wwq': wwq,
            'yq_wcl': yq_wcl,
            'wyq_wzx': wyq_wzx,
        })

# Sort by 未完结可做功 descending
financier_data.sort(key=lambda x: x['wwxg'], reverse=True)

# Create new sheet - TEXT ONLY, no cell coloring
ws_new = wb.create_sheet('日度公示汇总表' + today_str)

thin_border = Border(
    left=Side(style='thin'),
    right=Side(style='thin'),
    top=Side(style='thin'),
    bottom=Side(style='thin')
)
text_font = Font(name='微软雅黑', size=10)
header_font = Font(name='微软雅黑', size=11, bold=True)

# Headers
headers = [
    '序号', '理财师', '日期',
    '未完结', '本月逾期', '未完结可做功', '未采纳',
    '今天+未来3日将逾期', '今天到期',
    '未过期待完结总数', '预期完结率', '未逾期未执行数'
]

for c, h in enumerate(headers, 1):
    cell = ws_new.cell(1, c)
    cell.value = h
    cell.font = header_font
    cell.alignment = Alignment(horizontal='center', vertical='center')
    cell.border = thin_border
    # NO fill color - text only

# Data rows - TEXT format, no cell coloring
for i, data in enumerate(financier_data, 1):
    r = i + 1
    row_vals = [
        str(i),
        data['name'],
        today_full,
        str(data['ww']),
        str(data['byq']),
        str(data['wwxg']),
        str(data['wcn']),
        str(data['yq3']),
        str(data['dq']),
        str(data['wwq']),
        str(data['yq_wcl']),
        str(data['wyq_wzx']),
    ]
    for c, val in enumerate(row_vals, 1):
        cell = ws_new.cell(r, c)
        cell.value = val
        cell.font = text_font
        cell.alignment = Alignment(horizontal='center', vertical='center')
        cell.border = thin_border
        # NO fill - purely text

# Column widths
col_widths = [6, 12, 12, 8, 10, 14, 8, 18, 10, 16, 12, 14]
for i, w in enumerate(col_widths, 1):
    ws_new.column_dimensions[get_column_letter(i)].width = w

print(f'Task 2 done: created 日度公示汇总表{today_str} with {len(financier_data)} rows, text-only')

# ============================================================
# Task 3: Set sheet TAB color to light blue for all new sheets
# This changes the bottom tab color, NOT cell fills
# ============================================================
new_sheet_names = [
    '鑫服务待执行明细表' + today_str,
    '未完结明细表' + today_str,
    '鑫服务分数概览' + today_str,
    '日度公示汇总表' + today_str,
]

for sn in new_sheet_names:
    if sn in wb.sheetnames:
        wb[sn].sheet_properties.tabColor = LIGHT_BLUE_TAB

print(f'Task 3 done: set tab color to light blue for {len(new_sheet_names)} sheets')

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