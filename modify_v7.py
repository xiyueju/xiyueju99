import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment
from copy import copy
import re

src = r'C:\Users\喜阅\Desktop\鑫服务_modified_v6.xlsx'
dst = r'C:\Users\喜阅\Desktop\鑫服务_modified_v7.xlsx'

wb = openpyxl.load_workbook(src)

# Color fills
LIGHT_PINK_FILL = PatternFill(start_color='FFB6C1', end_color='FFB6C1', fill_type='solid')

# ============================================================
# Task 1: 未完结明细表 - 调整汇总行顺序
# 当前Row1: 未完结X条 | 未采纳Y条 | 未完结可做功Z条
# 当前Row2: 今天+未来3日将逾期: X  |  本月逾期W条  ...  今天到期: Z
# 新Row1: 未完结X条 | 本月逾期W条 | 未完结可做功Z条 | 未采纳Y条
# 新Row2: 今天+未来3日将逾期: X  |  今天到期: Z  (remove 本月逾期)
# ============================================================
ws_wwx = wb['未完结明细表']

for r in range(2, ws_wwx.max_row + 1):
    col_c = ws_wwx.cell(r, 3).value
    if col_c == '汇总':
        col_b_val = str(ws_wwx.cell(r, 2).value)

        # Extract values from Row1: "未完结X条 | 未采纳Y条 | 未完结可做功Z条"
        ww_match = re.search(r'未完结(\d+)条', col_b_val)
        wcn_match = re.search(r'未采纳(\d+)条', col_b_val)
        wwxg_match = re.search(r'未完结可做功(\d+)条', col_b_val)

        ww_count = ww_match.group(1) if ww_match else '0'
        wcn_count = wcn_match.group(1) if wcn_match else '0'
        wwxg_count = wwxg_match.group(1) if wwxg_match else '0'

        # Get Row2 (next row) to extract 本月逾期
        row2_r = r + 1
        row2_b = str(ws_wwx.cell(row2_r, 2).value) if ws_wwx.cell(row2_r, 2).value else ''
        byq_match = re.search(r'本月逾期(\d+)条', row2_b)
        byq_count = byq_match.group(1) if byq_match else '0'

        # Reconstruct Row1: 未完结X条 | 本月逾期W条 | 未完结可做功Z条 | 未采纳Y条
        new_row1 = '未完结' + ww_count + '条 | 本月逾期' + byq_count + '条 | 未完结可做功' + wwxg_count + '条 | 未采纳' + wcn_count + '条'
        ws_wwx.cell(r, 2).value = new_row1

        # Reconstruct Row2: remove 本月逾期, keep the rest
        # Current format: "今天+未来3日将逾期: X  |  本月逾期W条" ... "今天到期: Z"
        # Remove "本月逾期W条" part
        if byq_match:
            # Remove " |  本月逾期W条"
            new_row2 = row2_b.replace('  |  本月逾期' + byq_count + '条', '')
            new_row2 = new_row2.replace('| 本月逾期' + byq_count + '条', '')
            new_row2 = new_row2.replace('本月逾期' + byq_count + '条  |  ', '')
            new_row2 = new_row2.replace('本月逾期' + byq_count + '条 | ', '')
            # If 本月逾期 is the only remaining part, clear it
            new_row2 = new_row2.strip()
            ws_wwx.cell(row2_r, 2).value = new_row2 if new_row2 else None

print('Task 1 done: reordered summary rows')

# ============================================================
# Task 2: 复制sheet + 重命名
# ============================================================
ws_original = wb['鑫服务分数总览-面板']

# Create a copy of the sheet
ws_new = wb.copy_worksheet(ws_original)
ws_new.title = '新服务分数概览'

# Rename original
ws_original.title = '新服务总数总览-总板'

print('Task 2 done: copied and renamed sheets')

# ============================================================
# Task 3: 新服务分数概览 - 完结率列(Col11)后6名标注浅粉色
# ============================================================
ws_overview = wb['新服务分数概览']

# Collect all data rows (row 3 to max_row) with their 完结率 value
# Col11 = 完结率 (decimal like 0.902), displayed as percentage
completion_rates = []
for r in range(3, ws_overview.max_row + 1):
    val = ws_overview.cell(r, 11).value
    name = ws_overview.cell(r, 4).value  # 理财师名称
    if val is not None and name is not None:
        try:
            num = float(val)
            completion_rates.append((r, num))
        except:
            pass

# Sort by 完结率 ascending, take bottom 6
completion_rates.sort(key=lambda x: x[1])
bottom6_rows = [item[0] for item in completion_rates[:6]]

for r in bottom6_rows:
    ws_overview.cell(r, 11).fill = LIGHT_PINK_FILL

# Write bottom6 info to verify file
with open(r'c:\Users\喜阅\.codefuse\default_project\v7_verify.txt', 'w', encoding='utf-8') as vf:
    vf.write('Bottom 6 of 完结率:\n')
    for item in completion_rates[:6]:
        vf.write(f'  Row{item[0]}: {item[1]} ({item[1]*100:.2f}%)\n')

print('Task 3 done: marked bottom 6 of completion rate')

# ============================================================
# Task 4: 新服务分数概览 - 要点平均采纳率(Col12)低于90%标注浅粉色
# ============================================================
adoption_marked = 0
for r in range(3, ws_overview.max_row + 1):
    val = ws_overview.cell(r, 12).value  # 要点平均采纳率
    if val is not None:
        try:
            num = float(val)
            if num < 0.9:  # 90% = 0.9 in decimal
                ws_overview.cell(r, 12).fill = LIGHT_PINK_FILL
                adoption_marked += 1
        except:
            pass

with open(r'c:\Users\喜阅\.codefuse\default_project\v7_verify.txt', 'a', encoding='utf-8') as vf:
    vf.write(f'\n要点平均采纳率 < 90%: marked {adoption_marked} cells\n')

print('Task 4 done: marked adoption rate < 90%')

# ============================================================
# Task 5: 在数据行后添加标注标准说明
# ============================================================
# Find the last data row (first completely empty row after data)
last_data_row = 2
for r in range(3, ws_overview.max_row + 1):
    if ws_overview.cell(r, 4).value is not None:  # 理财师名称 column
        last_data_row = r

legend_start = last_data_row + 2  # Leave one blank row

# Build legend with color samples
legend_data = [
    ('标注标准说明', None),
    ('', None),
    ('新服务时机预期水位分：', None),
    ('  < 90分', PatternFill(start_color='FADBD8', end_color='FADBD8', fill_type='solid')),
    ('  90~95分', PatternFill(start_color='F9E79F', end_color='F9E79F', fill_type='solid')),
    ('  > 95分', PatternFill(start_color='ABEBC6', end_color='ABEBC6', fill_type='solid')),
    ('', None),
    ('水位分：', None),
    ('  < 90分', PatternFill(start_color='FADBD8', end_color='FADBD8', fill_type='solid')),
    ('  < 95分', PatternFill(start_color='F9E79F', end_color='F9E79F', fill_type='solid')),
    ('', None),
    ('中立客观分：', None),
    ('  < 90分', PatternFill(start_color='FADBD8', end_color='FADBD8', fill_type='solid')),
    ('  < 95分', PatternFill(start_color='F9E79F', end_color='F9E79F', fill_type='solid')),
    ('', None),
    ('鑫服务时机完结率：', None),
    ('  后6名', PatternFill(start_color='FFB6C1', end_color='FFB6C1', fill_type='solid')),
    ('', None),
    ('鑫服务时机要点平均采纳率：', None),
    ('  < 90%', PatternFill(start_color='FFB6C1', end_color='FFB6C1', fill_type='solid')),
]

for i, (text, fill) in enumerate(legend_data):
    row_num = legend_start + i
    ws_overview.cell(row_num, 1).value = text
    ws_overview.cell(row_num, 1).font = Font(name='微软雅黑', size=10)
    if fill:
        # Apply fill to col A and col B as a color sample
        ws_overview.cell(row_num, 2).fill = fill
        ws_overview.cell(row_num, 2).value = '  '
    # Bold for category headers
    if text and not text.startswith(' ') and text != '标注标准说明':
        ws_overview.cell(row_num, 1).font = Font(name='微软雅黑', size=10, bold=True)
    if text == '标注标准说明':
        ws_overview.cell(row_num, 1).font = Font(name='微软雅黑', size=12, bold=True)

print('Task 5 done: added legend')

# Save
wb.save(dst)
print('All done! Saved to v7')