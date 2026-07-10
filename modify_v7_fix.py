import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment
import re

src = r'C:\Users\喜阅\Desktop\鑫服务_modified_v6.xlsx'
dst = r'C:\Users\喜阅\Desktop\鑫服务_modified_v7.xlsx'

wb = openpyxl.load_workbook(src)

LIGHT_PINK_FILL = PatternFill(start_color='FFB6C1', end_color='FFB6C1', fill_type='solid')

# ============================================================
# Task 1: 未完结明细表 - 调整汇总行顺序
# ============================================================
ws_wwx = wb['未完结明细表']

for r in range(2, ws_wwx.max_row + 1):
    col_c = ws_wwx.cell(r, 3).value
    if col_c == '汇总':
        col_b_val = str(ws_wwx.cell(r, 2).value)

        ww_match = re.search(r'未完结(\d+)条', col_b_val)
        wcn_match = re.search(r'未采纳(\d+)条', col_b_val)
        wwxg_match = re.search(r'未完结可做功(\d+)条', col_b_val)

        ww_count = ww_match.group(1) if ww_match else '0'
        wcn_count = wcn_match.group(1) if wcn_match else '0'
        wwxg_count = wwxg_match.group(1) if wwxg_match else '0'

        row2_r = r + 1
        row2_b = str(ws_wwx.cell(row2_r, 2).value) if ws_wwx.cell(row2_r, 2).value else ''
        byq_match = re.search(r'本月逾期(\d+)条', row2_b)
        byq_count = byq_match.group(1) if byq_match else '0'

        new_row1 = '未完结' + ww_count + '条 | 本月逾期' + byq_count + '条 | 未完结可做功' + wwxg_count + '条 | 未采纳' + wcn_count + '条'
        ws_wwx.cell(r, 2).value = new_row1

        # Remove 本月逾期 from Row 2
        if byq_match:
            new_row2 = row2_b
            # Try various separator patterns
            patterns_to_remove = [
                '  |  本月逾期' + byq_count + '条',
                ' | 本月逾期' + byq_count + '条',
                '| 本月逾期' + byq_count + '条',
                '本月逾期' + byq_count + '条  |  ',
                '本月逾期' + byq_count + '条 | ',
                '本月逾期' + byq_count + '条',
            ]
            for pat in patterns_to_remove:
                new_row2 = new_row2.replace(pat, '')
            new_row2 = new_row2.strip(' |').strip()
            ws_wwx.cell(row2_r, 2).value = new_row2 if new_row2 else None

print('Task 1 done')

# ============================================================
# Task 2: Copy sheet + rename
# ============================================================
ws_original = wb['鑫服务分数总览-面板']
ws_new = wb.copy_worksheet(ws_original)
ws_new.title = '新服务分数概览'
ws_original.title = '新服务总数总览-总板'

print('Task 2 done')

# ============================================================
# Task 3: 新服务分数概览 - 完结率列(Col11)后6名标注浅粉色
# ============================================================
ws_overview = wb['新服务分数概览']

# Find true last data row by checking ALL columns for row with meaningful data
# Data is in rows 3 to ~41. Row 2 is header. Check for any non-None value in key columns.
last_data_row = 2
for r in range(3, ws_overview.max_row + 1):
    # Check if row has data in any of the first 4 columns (team/group/name)
    has_data = False
    for c in range(1, 5):
        if ws_overview.cell(r, c).value is not None:
            has_data = True
            break
    if has_data:
        last_data_row = r

print(f'Last data row found: {last_data_row}')

# Collect completion rates for data rows only
completion_rates = []
for r in range(3, last_data_row + 1):
    val = ws_overview.cell(r, 11).value
    name = ws_overview.cell(r, 4).value
    if val is not None and name is not None:
        try:
            num = float(val)
            completion_rates.append((r, num, name))
        except:
            pass

# Sort ascending, take bottom 6
completion_rates.sort(key=lambda x: x[1])
bottom6 = completion_rates[:6]

for item in bottom6:
    ws_overview.cell(item[0], 11).fill = LIGHT_PINK_FILL

with open(r'c:\Users\喜阅\.codefuse\default_project\v7_verify2.txt', 'w', encoding='utf-8') as vf:
    vf.write(f'Last data row: {last_data_row}\n')
    vf.write('Bottom 6 of completion rate:\n')
    for item in bottom6:
        vf.write(f'  Row{item[0]}: {item[2]} = {item[1]:.4f} ({item[1]*100:.2f}%)\n')

print('Task 3 done')

# ============================================================
# Task 4: 要点平均采纳率(Col12)低于90%标注浅粉色
# ============================================================
adoption_marked = 0
for r in range(3, last_data_row + 1):
    val = ws_overview.cell(r, 12).value
    if val is not None:
        try:
            num = float(val)
            if num < 0.9:
                ws_overview.cell(r, 12).fill = LIGHT_PINK_FILL
                adoption_marked += 1
        except:
            pass

with open(r'c:\Users\喜阅\.codefuse\default_project\v7_verify2.txt', 'a', encoding='utf-8') as vf:
    vf.write(f'\nAdoption rate < 90%: {adoption_marked} cells marked\n')

print('Task 4 done')

# ============================================================
# Task 5: 添加标注标准说明（在数据行之后）
# ============================================================
legend_start = last_data_row + 2  # Leave 1 blank row after data

legend_data = [
    ('标注标准说明', None, True, 12),
    ('', None, False, 10),
    ('新服务时机预期水位分(U列)：', None, True, 10),
    ('  < 90分', PatternFill(start_color='FADBD8', end_color='FADBD8', fill_type='solid'), False, 10),
    ('  90~95分', PatternFill(start_color='F9E79F', end_color='F9E79F', fill_type='solid'), False, 10),
    ('  > 95分', PatternFill(start_color='ABEBC6', end_color='ABEBC6', fill_type='solid'), False, 10),
    ('', None, False, 10),
    ('水位分(E列)：', None, True, 10),
    ('  < 90分', PatternFill(start_color='FADBD8', end_color='FADBD8', fill_type='solid'), False, 10),
    ('  < 95分', PatternFill(start_color='F9E79F', end_color='F9E79F', fill_type='solid'), False, 10),
    ('', None, False, 10),
    ('中立客观分(O列)：', None, True, 10),
    ('  < 90分', PatternFill(start_color='FADBD8', end_color='FADBD8', fill_type='solid'), False, 10),
    ('  < 95分', PatternFill(start_color='F9E79F', end_color='F9E79F', fill_type='solid'), False, 10),
    ('', None, False, 10),
    ('鑫服务时机完结率(K列)：', None, True, 10),
    ('  后6名', PatternFill(start_color='FFB6C1', end_color='FFB6C1', fill_type='solid'), False, 10),
    ('', None, False, 10),
    ('鑫服务时机要点平均采纳率(L列)：', None, True, 10),
    ('  < 90%', PatternFill(start_color='FFB6C1', end_color='FFB6C1', fill_type='solid'), False, 10),
]

for i, (text, fill, bold, size) in enumerate(legend_data):
    row_num = legend_start + i
    ws_overview.cell(row_num, 1).value = text
    ws_overview.cell(row_num, 1).font = Font(name='微软雅黑', size=size, bold=bold)
    if fill:
        ws_overview.cell(row_num, 2).fill = fill
        ws_overview.cell(row_num, 2).value = '  '

print(f'Task 5 done: legend starts at row {legend_start}')

# Save
wb.save(dst)
print('All done! Saved to v7')