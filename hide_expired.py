import openpyxl
from copy import copy
import os

filepath = os.path.join(os.environ['USERPROFILE'], 'Desktop', '鑫服务_modified_v4.xlsx')
wb = openpyxl.load_workbook(filepath)

ws = wb.worksheets[5]  # 未完结明细表

# ============================================================
# 1. 统计每个理财师的逾期记录数（距过期天数 <= 0）
# ============================================================
expired_count = {}  # 理财师 -> 逾期条数
current_name = None

for r in range(2, ws.max_row + 1):
    name_val = ws.cell(r, 1).value
    type_val = ws.cell(r, 3).value
    days_val = ws.cell(r, 4).value

    # 汇总行跳过
    if type_val == '汇总':
        continue

    # 更新当前理财师
    if name_val is not None:
        current_name = name_val

    # 统计逾期（距过期天数 <= 0）
    if current_name and days_val is not None and isinstance(days_val, (int, float)) and days_val <= 0:
        expired_count[current_name] = expired_count.get(current_name, 0) + 1

# ============================================================
# 2. 隐藏逾期行 + 在汇总行中添加"本月逾期X条"
# ============================================================
current_name = None
summary_rows = []  # 记录每个理财师的汇总行号

for r in range(2, ws.max_row + 1):
    name_val = ws.cell(r, 1).value
    type_val = ws.cell(r, 3).value
    days_val = ws.cell(r, 4).value

    if type_val == '汇总':
        # 在汇总续行(r+1)后追加逾期信息
        # 找到续行
        next_r = r + 1
        if next_r <= ws.max_row:
            # 在续行第2列追加逾期信息
            old_val = ws.cell(next_r, 2).value or ''
            exp = expired_count.get(current_name, 0)
            overdue_text = f'本月逾期{exp}条'
            ws.cell(next_r, 2).value = f'{old_val}  |  {overdue_text}' if old_val else overdue_text
            # 复制样式
            ws.cell(next_r, 2).font = copy(ws.cell(r, 2).font)
        continue

    if name_val is not None:
        current_name = name_val

    # 隐藏逾期行
    if days_val is not None and isinstance(days_val, (int, float)) and days_val <= 0:
        ws.row_dimensions[r].hidden = True

# ============================================================
# 3. 保存
# ============================================================
new_path = filepath.replace('_v4.xlsx', '_v5.xlsx')
wb.save(new_path)

dst = os.path.join(os.environ['USERPROFILE'], 'Desktop', '鑫服务.xlsx')
try:
    import shutil
    shutil.copy2(new_path, dst)
    print(f'保存到 {dst}')
except PermissionError:
    pass

print(f'完成，逾期隐藏统计: {expired_count}')
print(f'文件: {new_path}')