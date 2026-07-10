import openpyxl
from openpyxl.styles import PatternFill, Font
from datetime import datetime

src = r'C:\Users\喜阅\Desktop\鑫服务_modified_v7.xlsx'
dst = r'C:\Users\喜阅\Desktop\鑫服务.xlsx'  # Save directly to original file

wb = openpyxl.load_workbook(src)

# Color: 浅红色 FADBD8 (replaces 浅粉色 FFB6C1)
LIGHT_RED_FILL = PatternFill(start_color='FADBD8', end_color='FADBD8', fill_type='solid')
LIGHT_PINK_FILL_OLD = PatternFill(start_color='FFB6C1', end_color='FFB6C1', fill_type='solid')

# Get today's date as MMDD
today_str = datetime.now().strftime('%m%d')  # e.g., "0706"

# ============================================================
# Task 1: In 新服务分数概览, change 浅粉色(FFB6C1) -> 浅红色(FADBD8)
# ============================================================
ws = wb['新服务分数概览']

changed_cells = 0
for r in range(1, ws.max_row + 1):
    for c in range(1, ws.max_column + 1):
        cell = ws.cell(r, c)
        if cell.fill and cell.fill.start_color and cell.fill.start_color.rgb:
            rgb = str(cell.fill.start_color.rgb)
            if 'FFB6C1' in rgb:
                cell.fill = LIGHT_RED_FILL
                changed_cells += 1

print(f'Changed {changed_cells} cells from pink to light red')

# Also update legend text: "后6名" and "< 90%" should mention 浅红色 not 浅粉色
for r in range(1, ws.max_row + 1):
    a_val = ws.cell(r, 1).value
    if a_val:
        a_str = str(a_val)
        if '浅粉色' in a_str:
            ws.cell(r, 1).value = a_str.replace('浅粉色', '浅红色')
        # Also fix the "后6名" and "< 90%" entries - they had color sample in col B
        # We already changed the fill above, but let's also make sure text is accurate

# Update specific legend entries
for r in range(1, ws.max_row + 1):
    a_val = ws.cell(r, 1).value
    if a_val:
        a_str = str(a_val)
        # The legend items for 完结率 and 采纳率 should reference 浅红色
        # Let me check if they need updating (they used the FFB6C1 fill in col B which we already changed)
        pass

print('Task 1 done: pink -> light red')

# ============================================================
# Task 2: Rename sheet: 新服务分数概览 -> 鑫服务分数概览0706
# ============================================================
ws.title = '鑫服务分数概览' + today_str

print(f'Task 2 done: renamed to {ws.title}')

# ============================================================
# Task 3: Save to original file
# ============================================================
try:
    wb.save(dst)
    print(f'Saved to {dst}')
except PermissionError:
    # If Excel has the file open, save to a temp name and notify
    alt = r'C:\Users\喜阅\Desktop\鑫服务_temp.xlsx'
    wb.save(alt)
    print(f'PERMISSION ERROR: Could not save to original. Saved to {alt}')
    print('Please close Excel and re-run, or rename the temp file manually.')
except Exception as e:
    print(f'Error saving: {e}')
    alt = r'C:\Users\喜阅\Desktop\鑫服务_v8.xlsx'
    wb.save(alt)
    print(f'Saved fallback to {alt}')