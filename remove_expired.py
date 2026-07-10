import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import os

filepath = os.path.join(os.environ['USERPROFILE'], 'Desktop', '鑫服务_modified_v4.xlsx')
wb = openpyxl.load_workbook(filepath)

ws = wb.worksheets[5]  # 未完结明细表

# 收集所有非过期、非汇总行的数据（距过期天数 > 0）
headers = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
header_fills = []
header_fonts = []
header_aligns = []
header_borders = []
for c in range(1, ws.max_column + 1):
    cell = ws.cell(1, c)
    header_fills.append(cell.fill)
    header_fonts.append(cell.font)
    header_aligns.append(cell.alignment)
    header_borders.append(cell.border)

kept_data = []  # list of rows, each row is list of (value, font, fill, alignment, border)
removed_count = 0

r = 2
while r <= ws.max_row:
    days_val = ws.cell(r, 4).value  # D列: 距过期天数
    type_val = ws.cell(r, 3).value  # C列: 类型
    
    # 汇总行（类型=汇总）保留条件：上面有明细行才保留（后面处理）
    # 普通行：距过期天数 > 0 才保留
    if type_val == '汇总':
        # 汇总行及续行保留（后面统一判断）
        r += 1
        continue
    
    if days_val is not None and isinstance(days_val, (int, float)) and days_val <= 0:
        removed_count += 1
        r += 1
        continue
    
    r += 1

# 更简单的方式：重建整张表，只保留距过期天数>0的记录
# 先读取所有数据行，按理财师分组
records_by_name = {}
summary_by_name = {}
current_name = None
current_records = []
current_summary = None
current_summary2 = None

for r in range(2, ws.max_row + 1):
    type_val = ws.cell(r, 3).value
    name_val = ws.cell(r, 1).value
    days_val = ws.cell(r, 4).value
    
    if type_val == '汇总':
        # 这是汇总行
        current_summary = []
        for c in range(1, ws.max_column + 1):
            cell = ws.cell(r, c)
            current_summary.append((cell.value, cell.font, cell.fill, cell.alignment, cell.border))
        # 下一行是续行
        if r + 1 <= ws.max_row:
            current_summary2 = []
            for c in range(1, ws.max_column + 1):
                cell = ws.cell(r + 1, c)
                current_summary2.append((cell.value, cell.font, cell.fill, cell.alignment, cell.border))
        # 保存
        if current_name:
            # 只保留距过期天数>0的记录
            filtered = [rec for rec in current_records if rec[3][0] is not None and isinstance(rec[3][0], (int, float)) and rec[3][0] > 0]
            if filtered:
                records_by_name[current_name] = filtered
                summary_by_name[current_name] = (current_summary, current_summary2)
        current_name = None
        current_records = []
        current_summary = None
        current_summary2 = None
        continue
    
    if type_val == '汇总':
        continue
    
    # 普通数据行
    if name_val is not None and name_val != current_name:
        if current_name:
            filtered = [rec for rec in current_records if rec[3][0] is not None and isinstance(rec[3][0], (int, float)) and rec[3][0] > 0]
            if filtered:
                records_by_name[current_name] = filtered
        current_name = name_val
        current_records = []
    
    row_data = []
    for c in range(1, ws.max_column + 1):
        cell = ws.cell(r, c)
        row_data.append((cell.value, cell.font, cell.fill, cell.alignment, cell.border))
    current_records.append(row_data)

# 最后一个理财师
if current_name:
    filtered = [rec for rec in current_records if rec[3][0] is not None and isinstance(rec[3][0], (int, float)) and rec[3][0] > 0]
    if filtered:
        records_by_name[current_name] = filtered

# 重建sheet
old_title = ws.title
del wb[old_title]
ws_new = wb.create_sheet(old_title)

# 写表头
for c in range(1, len(headers) + 1):
    cell = ws_new.cell(1, c)
    cell.value = headers[c - 1]
    cell.font = header_fonts[c - 1]
    cell.fill = header_fills[c - 1]
    cell.alignment = header_aligns[c - 1]
    cell.border = header_borders[c - 1]
    ws_new.column_dimensions[get_column_letter(c)].width = [14, 16, 10, 14, 18, 16][c - 1]

row = 2
total_kept = 0
total_removed = 0

# 按未完结数量降序排列理财师
sorted_names = sorted(records_by_name.keys(), 
    key=lambda n: sum(1 for r in records_by_name[n] if r[2][0] == '未完结'), reverse=True)

for name in sorted_names:
    recs = records_by_name[name]
    for rec in recs:
        for c, (val, font, fill, align, border) in enumerate(rec, 1):
            cell = ws_new.cell(row, c)
            cell.value = val
            cell.font = font
            cell.fill = fill
            cell.alignment = align
            cell.border = border
        row += 1
        total_kept += 1
    
    # 汇总行
    if name in summary_by_name:
        sum1, sum2 = summary_by_name[name]
        for c, (val, font, fill, align, border) in enumerate(sum1, 1):
            cell = ws_new.cell(row, c)
            cell.value = val
            cell.font = font
            cell.fill = fill
            cell.alignment = align
            cell.border = border
        row += 1
        for c, (val, font, fill, align, border) in enumerate(sum2, 1):
            cell = ws_new.cell(row, c)
            cell.value = val
            cell.font = font
            cell.fill = fill
            cell.alignment = align
            cell.border = border
        row += 1

ws_new.freeze_panes = 'A2'

# 保存
new_path = filepath.replace('_v4.xlsx', '_v5.xlsx')
wb.save(new_path)

# 也复制到鑫服务.xlsx
dst = os.path.join(os.environ['USERPROFILE'], 'Desktop', '鑫服务.xlsx')
try:
    import shutil
    shutil.copy2(new_path, dst)
except PermissionError:
    pass

print(f'保留 {total_kept} 条未过期记录，保存到 {new_path}')