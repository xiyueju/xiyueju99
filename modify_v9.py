import openpyxl
from openpyxl.styles import PatternFill, Font
from datetime import datetime

src = r'C:\Users\喜阅\Desktop\鑫服务.xlsx'
dst = r'C:\Users\喜阅\Desktop\鑫服务.xlsx'

wb = openpyxl.load_workbook(src)

# Today date string
today_str = datetime.now().strftime('%m%d')  # 0706

LIGHT_PINK_FILL = PatternFill(start_color='FFB6C1', end_color='FFB6C1', fill_type='solid')

# Colors to replace (all conditional formatting colors → 浅粉色)
COLORS_TO_REPLACE = ['FADBD8', 'F9E79F', 'ABEBC6', 'FFB6C1']  # 浅红, 浅黄, 浅绿, 浅粉(already)

# ============================================================
# Task 1: Add date suffix to newly generated sheet names
# ============================================================
# Newly generated sheets: 鑫服务待执行明细表, 未完结明细表, 鑫服务分数概览
# (Original sheets: 新服务总数总览-总板, 鑫服务完结底表-分板, 鑫服务已完结未采纳底表-分板, 中立客观-分板)

new_sheets = {
    '鑫服务待执行明细表': '鑫服务待执行明细表' + today_str,
    '未完结明细表': '未完结明细表' + today_str,
}

for old_name, new_name in new_sheets.items():
    if old_name in wb.sheetnames:
        wb[old_name].title = new_name
        print(f'Renamed: {old_name} -> {new_name}')
    else:
        print(f'Not found: {old_name}')

# 鑫服务分数概览 already has date from previous run - check if it needs updating
overview_sheet = None
for s in wb.sheetnames:
    if '鑫服务分数概览' in s:
        overview_sheet = s
        break

if overview_sheet:
    # Remove old date suffix if any and add current date
    base_name = '鑫服务分数概览'
    if overview_sheet != base_name + today_str:
        wb[overview_sheet].title = base_name + today_str
        print(f'Renamed: {overview_sheet} -> {base_name + today_str}')
    else:
        print(f'Already correct: {overview_sheet}')

print('Task 1 done')

# ============================================================
# Task 2: Change ALL conditional formatting colors to 浅粉色
# ============================================================
ws_overview = wb['鑫服务分数概览' + today_str]

changed = 0
for r in range(1, ws_overview.max_row + 1):
    for c in range(1, ws_overview.max_column + 1):
        cell = ws_overview.cell(r, c)
        if cell.fill and cell.fill.start_color and cell.fill.start_color.rgb:
            rgb = str(cell.fill.start_color.rgb)
            for color in COLORS_TO_REPLACE:
                if color in rgb:
                    cell.fill = LIGHT_PINK_FILL
                    changed += 1
                    break

print(f'Task 2 done: changed {changed} cells to light pink')

# ============================================================
# Task 3: Update legend text
# ============================================================
for r in range(1, ws_overview.max_row + 1):
    a_val = ws_overview.cell(r, 1).value
    if a_val:
        a_str = str(a_val)
        updated = a_str
        updated = updated.replace('浅红色', '浅粉色')
        updated = updated.replace('浅黄色', '浅粉色')
        updated = updated.replace('浅绿色', '浅粉色')

        # Also update the legend items with color samples in col B
        if a_str != updated:
            ws_overview.cell(r, 1).value = updated

        # Update color samples in col B to 浅粉色
        b_fill = ws_overview.cell(r, 2).fill
        if b_fill and b_fill.start_color and b_fill.start_color.rgb:
            rgb = str(b_fill.start_color.rgb)
            for color in COLORS_TO_REPLACE:
                if color in rgb:
                    ws_overview.cell(r, 2).fill = LIGHT_PINK_FILL
                    break

# Rebuild the legend to reflect the new single-color scheme
# Find legend start row
legend_start = None
for r in range(1, ws_overview.max_row + 1):
    if ws_overview.cell(r, 1).value == '标注标准说明':
        legend_start = r
        break

if legend_start:
    # Clear existing legend (rows from legend_start to max_row in col A and B)
    for r in range(legend_start, ws_overview.max_row + 1):
        ws_overview.cell(r, 1).value = None
        ws_overview.cell(r, 2).value = None
        ws_overview.cell(r, 2).fill = PatternFill(fill_type=None)

    # Write new legend
    legend_data = [
        ('标注标准说明', True, 12, False),
        ('', False, 10, False),
        ('新服务时机预期水位分(U列)：', True, 10, False),
        ('  未达标标注浅粉色', False, 10, True),
        ('', False, 10, False),
        ('水位分(E列)：', True, 10, False),
        ('  未达标标注浅粉色', False, 10, True),
        ('', False, 10, False),
        ('中立客观分(O列)：', True, 10, False),
        ('  未达标标注浅粉色', False, 10, True),
        ('', False, 10, False),
        ('鑫服务时机完结率(K列)：', True, 10, False),
        ('  后6名标注浅粉色', False, 10, True),
        ('', False, 10, False),
        ('鑫服务时机要点平均采纳率(L列)：', True, 10, False),
        ('  低于90%标注浅粉色', False, 10, True),
    ]

    for i, (text, bold, size, has_sample) in enumerate(legend_data):
        row_num = legend_start + i
        ws_overview.cell(row_num, 1).value = text
        ws_overview.cell(row_num, 1).font = Font(name='微软雅黑', size=size, bold=bold)
        if has_sample:
            ws_overview.cell(row_num, 2).fill = LIGHT_PINK_FILL
            ws_overview.cell(row_num, 2).value = '  '

print('Task 3 done: updated legend')

# Also update the 未完结明细表中条件格式 if any
ws_wwx_name = '未完结明细表' + today_str
if ws_wwx_name in wb.sheetnames:
    ws_wwx = wb[ws_wwx_name]
    wwx_changed = 0
    for r in range(1, ws_wwx.max_row + 1):
        for c in range(1, ws_wwx.max_column + 1):
            cell = ws_wwx.cell(r, c)
            if cell.fill and cell.fill.start_color and cell.fill.start_color.rgb:
                rgb = str(cell.fill.start_color.rgb)
                for color in COLORS_TO_REPLACE:
                    if color in rgb:
                        cell.fill = LIGHT_PINK_FILL
                        wwx_changed += 1
                        break
    print(f'未完结明细表0706: changed {wwx_changed} cells to light pink')

# Also update 鑫服务待执行明细表0706
ws_detail_name = '鑫服务待执行明细表' + today_str
if ws_detail_name in wb.sheetnames:
    ws_detail = wb[ws_detail_name]
    detail_changed = 0
    for r in range(1, ws_detail.max_row + 1):
        for c in range(1, ws_detail.max_column + 1):
            cell = ws_detail.cell(r, c)
            if cell.fill and cell.fill.start_color and cell.fill.start_color.rgb:
                rgb = str(cell.fill.start_color.rgb)
                for color in COLORS_TO_REPLACE:
                    if color in rgb:
                        cell.fill = LIGHT_PINK_FILL
                        detail_changed += 1
                        break
    print(f'鑫服务待执行明细表0706: changed {detail_changed} cells to light pink')

# ============================================================
# Save to original file
# ============================================================
try:
    wb.save(dst)
    print(f'Saved to {dst}')
except PermissionError:
    alt = r'C:\Users\喜阅\Desktop\鑫服务_temp.xlsx'
    wb.save(alt)
    print(f'PERMISSION ERROR: Excel may be open. Saved to {alt}')
except Exception as e:
    print(f'Error: {e}')