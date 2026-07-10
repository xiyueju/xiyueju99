import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from datetime import datetime, date

filepath = r'C:\Users\喜阅\Desktop\鑫服务_modified.xlsx'
wb = openpyxl.load_workbook(filepath)

today = date(2026, 7, 5)

# 通过索引获取sheet（避免编码问题）
# 0: 鑫服务分数总览-面板, 1: 鑫服务完结底表-分板, 2: 鑫服务已完结未采纳底表-分板
# 3: 中立客观-分板, 4: 鑫服务待执行明细表, 5: 未完结明细表
ws1 = wb.worksheets[4]  # 鑫服务待执行明细表
ws_old = wb.worksheets[5]  # 未完结明细表

# 打印sheet名确认
with open('sheet_check.txt', 'w', encoding='utf-8') as f:
    for i, s in enumerate(wb.sheetnames):
        f.write(f'{i}: {s}\n')
    f.write(f'\nTarget ws1: {ws1.title}\n')
    f.write(f'Target ws_old: {ws_old.title}\n')

# ============================================================
# 1. 鑫服务待执行明细表
# ============================================================
LIGHT_PINK_FILL = PatternFill(start_color='FFB6C1', end_color='FFB6C1', fill_type='solid')

# 找到目标列号
col_map = {}
for c in range(1, ws1.max_column + 1):
    val = ws1.cell(1, c).value
    if val:
        col_map[val] = c

# 标记浅粉色列
pink_headers = ['未完结', '今天+1+2+3天', '今天到期', '本周到期']
for h in pink_headers:
    if h in col_map:
        ws1.cell(1, col_map[h]).fill = LIGHT_PINK_FILL

# 按今天+1+2+3天降序排序（合计行放最后）
sort_col = col_map.get('今天+1+2+3天')
if sort_col:
    data_rows = []
    total_row = None
    for r in range(2, ws1.max_row + 1):
        name = ws1.cell(r, 1).value
        row_data = []
        for c in range(1, ws1.max_column + 1):
            row_data.append(ws1.cell(r, c).value)
        if name == '合计':
            total_row = row_data
        else:
            data_rows.append(row_data)
    
    data_rows.sort(key=lambda x: x[sort_col - 1] if isinstance(x[sort_col - 1], (int, float)) else 0, reverse=True)
    
    # 清除并重写
    for r in range(2, ws1.max_row + 1):
        for c in range(1, ws1.max_column + 1):
            ws1.cell(r, c).value = None
    
    for i, row in enumerate(data_rows):
        for c, val in enumerate(row, 1):
            ws1.cell(i + 2, c).value = val
    
    if total_row:
        total_r = len(data_rows) + 2
        for c, val in enumerate(total_row, 1):
            ws1.cell(total_r, c).value = val

with open('sheet_check.txt', 'a', encoding='utf-8') as f:
    f.write('\n鑫服务待执行明细表 - 排序和颜色完成\n')

# ============================================================
# 2. 未完结明细表 - 按图片格式重排
# ============================================================
records = []
for r in range(2, ws_old.max_row + 1):
    name = ws_old.cell(r, 3).value       # C: 理财师名称
    cust_id = ws_old.cell(r, 4).value     # D: 管户唯一ID
    expire_val = ws_old.cell(r, 7).value   # G: 逾期日期
    
    days_to_expire = None
    if isinstance(expire_val, datetime):
        days_to_expire = (expire_val.date() - today).days
    elif isinstance(expire_val, date):
        days_to_expire = (expire_val - today).days
    elif expire_val and str(expire_val) != 'null':
        try:
            dt = datetime.strptime(str(expire_val), '%Y-%m-%d %H:%M:%S')
            days_to_expire = (dt.date() - today).days
        except:
            pass
    
    if name and days_to_expire is not None:
        records.append({
            'name': name,
            'cust_id': cust_id,
            'days': days_to_expire,
            'expire_date': expire_val,
            'remind': '请及时完结!'
        })

records.sort(key=lambda x: x['days'])

# 删除旧sheet并重建
old_title = ws_old.title
del wb[old_title]
ws2 = wb.create_sheet(old_title)

# 清爽样式
HEADER_FONT = Font(name='微软雅黑', size=11, bold=True, color='2C3E50')
HEADER_FILL = PatternFill(start_color='EBF5FB', end_color='EBF5FB', fill_type='solid')
DATA_FONT = Font(name='微软雅黑', size=10, color='333333')
CENTER_ALIGN = Alignment(horizontal='center', vertical='center')
LEFT_ALIGN = Alignment(horizontal='left', vertical='center')
thin_border = Border(
    left=Side(style='thin', color='BDC3C7'),
    right=Side(style='thin', color='BDC3C7'),
    top=Side(style='thin', color='BDC3C7'),
    bottom=Side(style='thin', color='BDC3C7')
)

URGENT_FILL = PatternFill(start_color='FADBD8', end_color='FADBD8', fill_type='solid')
WARNING_FILL = PatternFill(start_color='F9E79F', end_color='F9E79F', fill_type='solid')
NORMAL_FILL = PatternFill(start_color='ABEBC6', end_color='ABEBC6', fill_type='solid')

new_headers = ['理财师', '管户ID', '距过期天数', '过期日期', '提醒']
col_widths = [14, 16, 14, 18, 16]

for c, (h, w) in enumerate(zip(new_headers, col_widths), 1):
    cell = ws2.cell(1, c)
    cell.value = h
    cell.font = HEADER_FONT
    cell.fill = HEADER_FILL
    cell.alignment = CENTER_ALIGN
    cell.border = thin_border
    ws2.column_dimensions[openpyxl.utils.get_column_letter(c)].width = w

for i, rec in enumerate(records, 2):
    row_data = [rec['name'], rec['cust_id'], rec['days'], rec['expire_date'], rec['remind']]
    for c, val in enumerate(row_data, 1):
        cell = ws2.cell(i, c)
        cell.value = val
        cell.font = DATA_FONT
        cell.border = thin_border
        if c in [1, 2]:
            cell.alignment = LEFT_ALIGN
        else:
            cell.alignment = CENTER_ALIGN
        
        days = rec['days']
        if days <= 1:
            cell.fill = URGENT_FILL
        elif days <= 3:
            cell.fill = WARNING_FILL
        elif days > 3:
            cell.fill = NORMAL_FILL

ws2.freeze_panes = 'A2'

with open('sheet_check.txt', 'a', encoding='utf-8') as f:
    f.write(f'未完结明细表 - 重排完成，共 {len(records)} 条记录\n')

# ============================================================
# 3. 替换原文件: 先保存到临时位置，再替换
# ============================================================
import os, shutil
tmp_path = filepath + '.tmp'
wb.save(tmp_path)
# 如果原文件被占用，尝试替换
try:
    os.replace(tmp_path, filepath)
    result = f'文件已保存: {filepath}'
except PermissionError:
    # 保留临时文件
    new_path = filepath.replace('_modified.xlsx', '_v2.xlsx')
    shutil.copy2(tmp_path, new_path)
    os.remove(tmp_path)
    result = f'原文件被占用，已保存到: {new_path}'

with open('sheet_check.txt', 'a', encoding='utf-8') as f:
    f.write(f'\n{result}\n')