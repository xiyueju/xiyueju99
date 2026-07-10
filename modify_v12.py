import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from datetime import datetime
import re

src = r'C:\Users\喜阅\Desktop\鑫服务.xlsx'
dst = r'C:\Users\喜阅\Desktop\鑫服务.xlsx'

wb = openpyxl.load_workbook(src)
today_str = datetime.now().strftime('%m%d')

# v3/v5 original color scheme
URGENT_FILL = PatternFill(start_color='FADBD8', end_color='FADBD8', fill_type='solid')   # 红: 距过期天数 ≤1
WARNING_FILL = PatternFill(start_color='F9E79F', end_color='F9E79F', fill_type='solid')  # 黄: 距过期天数 ≤3
NORMAL_FILL = PatternFill(start_color='ABEBC6', end_color='ABEBC6', fill_type='solid')   # 绿: 距过期天数 >3
CN_FILL = PatternFill(start_color='E8DAEF', end_color='E8DAEF', fill_type='solid')       # 紫: 未采纳
NO_FILL = PatternFill(fill_type=None)

LIGHT_BLUE_TAB = 'ADD8E6'

# ============================================================
# Task 1: Restore 未完结明细表0706 colors to v3/v5 scheme
# ============================================================
ws_wwx = wb['未完结明细表' + today_str]

# First clear ALL existing fills
for r in range(1, ws_wwx.max_row + 1):
    for c in range(1, ws_wwx.max_column + 1):
        ws_wwx.cell(r, c).fill = NO_FILL

# Re-apply header
header_fill = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
header_font = Font(name='微软雅黑', size=10, bold=True, color='FFFFFF')
for c in range(1, ws_wwx.max_column + 1):
    cell = ws_wwx.cell(1, c)
    cell.fill = header_fill
    cell.font = header_font

# Re-apply row colors based on 距过期天数 and 类型
restored = 0
for r in range(2, ws_wwx.max_row + 1):
    col_c = ws_wwx.cell(r, 3).value  # 类型
    col_d = ws_wwx.cell(r, 4).value  # 距过期天数

    # Skip hidden rows
    if ws_wwx.row_dimensions[r].hidden:
        continue

    # Skip summary rows (col C = '汇总')
    if col_c == '汇总':
        continue

    if col_c == '未完结':
        # Color based on 距过期天数
        if col_d is not None and isinstance(col_d, (int, float)):
            days = int(col_d)
            if days <= 1:
                fill = URGENT_FILL
            elif days <= 3:
                fill = WARNING_FILL
            else:
                fill = NORMAL_FILL
        else:
            fill = NORMAL_FILL

        for c in range(1, ws_wwx.max_column + 1):
            ws_wwx.cell(r, c).fill = fill
        restored += 1

    elif col_c == '未采纳':
        for c in range(1, ws_wwx.max_column + 1):
            ws_wwx.cell(r, c).fill = CN_FILL
        restored += 1

print(f'Task 1 done: restored colors for {restored} detail rows')

# ============================================================
# Task 2: Rebuild 日度公示汇总表0706 - one cell per financier
# ============================================================
old_name = '日度公示汇总表' + today_str
if old_name in wb.sheetnames:
    del wb[old_name]

ws_summary = wb['未完结明细表' + today_str]

financier_data = []
for r in range(2, ws_summary.max_row + 1):
    col_c = ws_summary.cell(r, 3).value
    if col_c == '汇总':
        col_a = ws_summary.cell(r, 1).value
        col_b = str(ws_summary.cell(r, 2).value) if ws_summary.cell(r, 2).value else ''
        if not col_a:
            continue
        name = str(col_a)

        # Parse: "未完结X条 | 本月逾期Y条 | 未完结可做功Z条 | 未采纳W条"
        ww = re.search(r'未完结(\d+)条', col_b)
        byq = re.search(r'本月逾期(\d+)条', col_b)
        wwxg = re.search(r'未完结可做功(\d+)条', col_b)
        wcn = re.search(r'未采纳(\d+)条', col_b)

        ww_val = ww.group(1) if ww else '0'
        byq_val = byq.group(1) if byq else '0'
        wwxg_val = wwxg.group(1) if wwxg else '0'
        wcn_val = wcn.group(1) if wcn else '0'

        # Row2 info
        row2_b = str(ws_summary.cell(r + 1, 2).value) if ws_summary.cell(r + 1, 2).value else ''
        yq3 = re.search(r'今天\+未来3日将逾期:\s*(\d+)', row2_b)
        dq = re.search(r'今天到期:\s*(\d+)', row2_b)
        yq3_val = yq3.group(1) if yq3 else '0'
        dq_val = dq.group(1) if dq else '0'

        # Other summary cols
        col_d = ws_summary.cell(r, 4).value  # 未过期待完结总数
        col_e = ws_summary.cell(r, 5).value  # 预期完结率
        col_f = ws_summary.cell(r, 6).value  # 未逾期未执行数
        wwq = str(col_d) if col_d is not None else '-'
        yq_wcl = str(col_e) if col_e else '-'
        wyq_wzx = str(col_f) if col_f is not None else '-'

        # Build summary text
        summary_text = (
            f'未完结{ww_val}条，本月逾期{byq_val}条，未完结可做功{wwxg_val}条，未采纳{wcn_val}条；'
            f'今天+未来3日将逾期{yq3_val}条，今天到期{dq_val}条；'
            f'未过期待完结总数{wwq}，预期完结率{yq_wcl}，未逾期未执行数{wyq_wzx}'
        )

        financier_data.append({
            'name': name,
            'wwxg': int(wwxg_val),
            'summary': summary_text,
        })

# Sort by 未完结可做功 descending
financier_data.sort(key=lambda x: x['wwxg'], reverse=True)

# Create new sheet
ws_new = wb.create_sheet('日度公示汇总表' + today_str)
ws_new.sheet_properties.tabColor = LIGHT_BLUE_TAB

# Simple format: 4 columns - 序号, 理财师, 日期, 汇总信息
headers = ['序号', '理财师', '日期', '汇总信息']
for c, h in enumerate(headers, 1):
    cell = ws_new.cell(1, c)
    cell.value = h
    cell.font = Font(name='微软雅黑', size=11, bold=True)
    cell.alignment = Alignment(horizontal='center', vertical='center')

thin_border = Border(
    left=Side(style='thin'), right=Side(style='thin'),
    top=Side(style='thin'), bottom=Side(style='thin')
)
text_font = Font(name='微软雅黑', size=10)

for i, data in enumerate(financier_data, 1):
    r = i + 1
    # 序号
    ws_new.cell(r, 1).value = str(i)
    ws_new.cell(r, 1).font = text_font
    ws_new.cell(r, 1).alignment = Alignment(horizontal='center', vertical='top')
    ws_new.cell(r, 1).border = thin_border

    # 理财师
    ws_new.cell(r, 2).value = data['name']
    ws_new.cell(r, 2).font = text_font
    ws_new.cell(r, 2).alignment = Alignment(horizontal='center', vertical='top')
    ws_new.cell(r, 2).border = thin_border

    # 日期
    ws_new.cell(r, 3).value = datetime.now().strftime('%Y-%m-%d')
    ws_new.cell(r, 3).font = text_font
    ws_new.cell(r, 3).alignment = Alignment(horizontal='center', vertical='top')
    ws_new.cell(r, 3).border = thin_border

    # 汇总信息 - ONE cell with all text
    ws_new.cell(r, 4).value = data['summary']
    ws_new.cell(r, 4).font = text_font
    ws_new.cell(r, 4).alignment = Alignment(wrap_text=True, vertical='top')
    ws_new.cell(r, 4).border = thin_border
    # Row height
    ws_new.row_dimensions[r].height = 45

# Header row border
for c in range(1, 5):
    ws_new.cell(1, c).border = thin_border

# Column widths
ws_new.column_dimensions['A'].width = 6
ws_new.column_dimensions['B'].width = 12
ws_new.column_dimensions['C'].width = 12
ws_new.column_dimensions['D'].width = 65

print(f'Task 2 done: created 日度公示汇总表{today_str} with {len(financier_data)} rows, one cell per financier')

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