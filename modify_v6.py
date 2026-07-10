import openpyxl
from openpyxl.styles import PatternFill
from copy import copy

src = r'C:\Users\喜阅\Desktop\鑫服务_modified_v5.xlsx'
dst = r'C:\Users\喜阅\Desktop\鑫服务_modified_v6.xlsx'

wb = openpyxl.load_workbook(src)

# ============================================================
# Task 1: 未完结明细表 - 在汇总行添加"未完结可做功X条"
# ============================================================
ws_wwx = wb['未完结明细表']

# Color fills
LIGHT_RED_FILL = PatternFill(start_color='FADBD8', end_color='FADBD8', fill_type='solid')
LIGHT_YELLOW_FILL = PatternFill(start_color='F9E79F', end_color='F9E79F', fill_type='solid')
LIGHT_GREEN_FILL = PatternFill(start_color='ABEBC6', end_color='ABEBC6', fill_type='solid')

# First, find all summary rows and the 理财师 they belong to
# Also collect per-理财师 data to count 未完结可做功 (未完结且距过期天数>0)
# Summary row format: Col A=理财师名 or None, Col B="未完结X条 | 未采纳Y条", Col C="汇总"

# Step 1: Collect all detail rows per 理财师, count 未完结 where 距过期天数 > 0
financier_wwxg_count = {}  # {name: count of 未完结 rows with 距过期天数 > 0}

for r in range(2, ws_wwx.max_row + 1):
    col_c = ws_wwx.cell(r, 3).value  # 类型
    col_d = ws_wwx.cell(r, 4).value  # 距过期天数
    col_a = ws_wwx.cell(r, 1).value  # 理财师

    # Skip summary rows (col C = "汇总")
    if col_c == '汇总' or col_c == '类型':
        continue

    # Only count 未完结 rows with 距过期天数 > 0
    if col_a and str(col_a) != '' and col_c == '未完结':
        if col_d is not None and isinstance(col_d, (int, float)) and col_d > 0:
            name = str(col_a)
            financier_wwxg_count[name] = financier_wwxg_count.get(name, 0) + 1

# Step 2: Update summary rows - append "未完结可做功X条" after "未采纳Y条"
for r in range(2, ws_wwx.max_row + 1):
    col_c = ws_wwx.cell(r, 3).value
    if col_c == '汇总':
        col_a_val = ws_wwx.cell(r, 1).value
        col_b_val = ws_wwx.cell(r, 2).value
        if col_a_val and col_b_val:
            name = str(col_a_val)
            wwxg = financier_wwxg_count.get(name, 0)
            # Current format: "未完结X条 | 未采纳Y条"
            # Append: " | 未完结可做功Z条"
            current = str(col_b_val)
            new_val = current + ' | 未完结可做功' + str(wwxg) + '条'
            ws_wwx.cell(r, 2).value = new_val

print('Task 1 done: added wwxg to summary rows')

# ============================================================
# Task 2: 鑫服务分数总览-面板 - 插入"新服务时机预期水位分"列
# ============================================================
ws_panel = wb['鑫服务分数总览-面板']

# Current columns (20 total):
# Col10 = J = 鑫服务时机预期完结率 (decimal, e.g., 0.958)
# Col19 = S = 预期中立客观完结率 (decimal, e.g., 1.0 or None)
# Col20 = T = 执行率

# Insert a new column at position 21 (after T)
ws_panel.insert_cols(21, 1)

# Set headers for new column
ws_panel.cell(1, 21).value = '新服务时机预期水位分'
ws_panel.cell(1, 21).fill = PatternFill(start_color='FFC0CB', end_color='FFC0CB', fill_type='solid')  # pink header
ws_panel.cell(2, 21).value = '新服务时机预期水位分'

# Also need to update merged cells headers if any - check row 1 header groups
# Row 1 group header for this new col should be a new group
# Actually, since the original has group headers in row 1, let me set it appropriately
# This is a composite of 鑫服务时机 and 中立客观, so let's label it as '综合'
ws_panel.cell(1, 21).value = '综合'

# Calculate values for data rows (rows 3 to max_row)
for r in range(3, ws_panel.max_row + 1):
    j_val = ws_panel.cell(r, 10).value  # 鑫服务时机预期完结率
    s_val = ws_panel.cell(r, 19).value  # 预期中立客观完结率

    if j_val is not None and s_val is not None:
        try:
            j_num = float(j_val)
            s_num = float(s_val)
            # Convert percentages (0-1) to 0-100 scale, then average
            new_val = (j_num * 100 + s_num * 100) / 2
            ws_panel.cell(r, 21).value = round(new_val, 2)
            ws_panel.cell(r, 21).number_format = '0.00'
        except (ValueError, TypeError):
            ws_panel.cell(r, 21).value = None
    elif j_val is not None:
        # Only J available, S is None
        try:
            j_num = float(j_val)
            new_val = j_num * 100  # Use J alone if S missing? No, formula requires both
            ws_panel.cell(r, 21).value = None  # Leave blank if both not available
        except:
            ws_panel.cell(r, 21).value = None
    else:
        ws_panel.cell(r, 21).value = None

print('Task 2 done: inserted new column')

# ============================================================
# Task 3: 条件格式 - 新服务时机预期水位分 (0-100 scale)
# <90 → 浅红色, ≤95 → 浅黄色, >95 → 浅绿色
# ============================================================
for r in range(3, ws_panel.max_row + 1):
    val = ws_panel.cell(r, 21).value
    if val is not None:
        try:
            num = float(val)
            if num < 90:
                ws_panel.cell(r, 21).fill = LIGHT_RED_FILL
            elif num <= 95:
                ws_panel.cell(r, 21).fill = LIGHT_YELLOW_FILL
            else:
                ws_panel.cell(r, 21).fill = LIGHT_GREEN_FILL
        except:
            pass

print('Task 3 done: conditional fill for new column')

# ============================================================
# Task 4: 条件格式 - 水位分 E列 (0-100 scale)
# <90 → 浅红色, <95 → 浅黄色 (no green tier)
# ============================================================
for r in range(3, ws_panel.max_row + 1):
    val = ws_panel.cell(r, 5).value  # E列 = 水位分
    if val is not None:
        try:
            num = float(val)
            if num < 90:
                ws_panel.cell(r, 5).fill = LIGHT_RED_FILL
            elif num < 95:
                ws_panel.cell(r, 5).fill = LIGHT_YELLOW_FILL
        except:
            pass

print('Task 4 done: conditional fill for 水位分')

# ============================================================
# Task 5: 条件格式 - 中立客观分 O列 (0-100 scale)
# <90 → 浅红色, <95 → 浅黄色 (same as 水位分)
# ============================================================
for r in range(3, ws_panel.max_row + 1):
    val = ws_panel.cell(r, 15).value  # O列 = 中立客观分
    if val is not None:
        try:
            num = float(val)
            if num < 90:
                ws_panel.cell(r, 15).fill = LIGHT_RED_FILL
            elif num < 95:
                ws_panel.cell(r, 15).fill = LIGHT_YELLOW_FILL
        except:
            pass

print('Task 5 done: conditional fill for 中立客观分')

# Save
wb.save(dst)
print('All done! Saved to v6')