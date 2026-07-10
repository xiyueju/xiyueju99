import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from datetime import datetime, date
from collections import defaultdict

filepath = r'C:\Users\喜阅\Desktop\鑫服务_modified.xlsx'
wb = openpyxl.load_workbook(filepath)

today = date(2026, 7, 5)

# ============================================================
# 1. 读取数据源
# ============================================================

# 1a. 鑫服务分数总览-面板：提取每个理财师的汇总数据
ws_panel = wb.worksheets[0]
panel_data = {}  # 理财师 -> {未过期待完结总数, 预期完结率, 未逾期未执行数}
for r in range(3, ws_panel.max_row + 1):
    name = ws_panel.cell(r, 4).value  # D: 理财师名称
    if name is None:
        continue
    col9 = ws_panel.cell(r, 9).value   # 鑫服务时机未过期待完结总数
    col10 = ws_panel.cell(r, 10).value # 鑫服务时机预期完结率
    col18 = ws_panel.cell(r, 18).value # 中立客观未逾期未执行数
    panel_data[name] = {
        '未过期待完结总数': col9 if col9 else 0,
        '预期完结率': col10,
        '未逾期未执行数': col18 if col18 else 0
    }

# 1b. 鑫服务待执行明细表：提取每个理财师的今天+1+2+3天、今天到期
ws_exec = wb.worksheets[4]  # 鑫服务待执行明细表
exec_data = {}  # 理财师 -> {今天+1+2+3天, 今天到期}
# 找列号
col_map_exec = {}
for c in range(1, ws_exec.max_column + 1):
    val = ws_exec.cell(1, c).value
    if val:
        col_map_exec[val] = c

for r in range(2, ws_exec.max_row + 1):
    name = ws_exec.cell(r, 1).value
    if name is None or name == '合计':
        continue
    t123 = ws_exec.cell(r, col_map_exec.get('今天+1+2+3天', 6)).value
    ttd = ws_exec.cell(r, col_map_exec.get('今天到期', 7)).value
    exec_data[name] = {
        '今天+1+2+3天': t123 if t123 else 0,
        '今天到期': ttd if ttd else 0
    }

# 1c. 鑫服务完结底表-分板：未完结记录
ws_wj = wb.worksheets[1]
wj_records = []
for r in range(2, ws_wj.max_row + 1):
    name = ws_wj.cell(r, 3).value
    cust_id = ws_wj.cell(r, 4).value
    expire_val = ws_wj.cell(r, 7).value
    
    status = ws_wj.cell(r, 9).value
    if not status or '未完结' not in str(status):
        continue
    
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
        wj_records.append({
            'name': name,
            'cust_id': cust_id,
            'days': days_to_expire,
            'expire_date': expire_val,
            'type': '未完结',
            'remind': '请及时完结!'
        })

# 1d. 鑫服务已完结未采纳底表-分板：未逾期未采纳记录
ws_cn = wb.worksheets[2]
cn_records = []
for r in range(2, ws_cn.max_row + 1):
    name = ws_cn.cell(r, 3).value   # C: 理财师名称
    cust_id = ws_cn.cell(r, 4).value # D: 管户id
    adopted = ws_cn.cell(r, 9).value  # I: 是否采纳求和
    end_val = ws_cn.cell(r, 6).value  # F: 最优结束时间
    
    # 未采纳 且 最优结束时间 > today（未逾期）
    if adopted is not None and float(adopted) == 0:
        is_not_expired = False
        if isinstance(end_val, datetime):
            is_not_expired = end_val.date() > today
        elif isinstance(end_val, date):
            is_not_expired = end_val > today
        elif end_val and str(end_val) != 'null':
            try:
                dt = datetime.strptime(str(end_val), '%Y-%m-%d %H:%M:%S')
                is_not_expired = dt.date() > today
            except:
                pass
        
        if is_not_expired and name:
            days_to_expire = None
            if isinstance(end_val, datetime):
                days_to_expire = (end_val.date() - today).days
            elif isinstance(end_val, date):
                days_to_expire = (end_val - today).days
            
            cn_records.append({
                'name': name,
                'cust_id': cust_id,
                'days': days_to_expire,
                'expire_date': end_val,
                'type': '未采纳',
                'remind': '请及时采纳!'
            })

# 合并所有记录，按理财师分组，再按距过期天数升序
all_records = wj_records + cn_records
records_by_name = defaultdict(list)
for rec in all_records:
    records_by_name[rec['name']].append(rec)

# 每个理财师内部排序：先未完结再未采纳，各按距过期天数升序
for name in records_by_name:
    records_by_name[name].sort(key=lambda x: (0 if x['type'] == '未完结' else 1, x['days'] if x['days'] is not None else 999))

# 理财师排序：按未完结数量降序
sorted_names = sorted(records_by_name.keys(), key=lambda n: sum(1 for r in records_by_name[n] if r['type'] == '未完结'), reverse=True)

print(f"数据准备完成: {len(wj_records)}条未完结, {len(cn_records)}条未采纳, 共{len(sorted_names)}位理财师")

# ============================================================
# 2. 重建未完结明细表
# ============================================================
old_title = wb.worksheets[5].title
del wb[old_title]
ws = wb.create_sheet(old_title)

# 样式定义
HEADER_FONT = Font(name='微软雅黑', size=11, bold=True, color='FFFFFF')
HEADER_FILL = PatternFill(start_color='5B9BD5', end_color='5B9BD5', fill_type='solid')
DATA_FONT = Font(name='微软雅黑', size=10, color='333333')
SUMMARY_FONT = Font(name='微软雅黑', size=10, bold=True, color='1F4E79')
SUMMARY_FILL = PatternFill(start_color='D6E4F0', end_color='D6E4F0', fill_type='solid')
CENTER_ALIGN = Alignment(horizontal='center', vertical='center')
LEFT_ALIGN = Alignment(horizontal='left', vertical='center')
thin_border = Border(
    left=Side(style='thin', color='BDC3C7'),
    right=Side(style='thin', color='BDC3C7'),
    top=Side(style='thin', color='BDC3C7'),
    bottom=Side(style='thin', color='BDC3C7')
)

# 颜色
WJ_URGENT = PatternFill(start_color='FADBD8', end_color='FADBD8', fill_type='solid')   # 未完结紧急(红)
WJ_WARN = PatternFill(start_color='F9E79F', end_color='F9E79F', fill_type='solid')     # 未完结注意(黄)
WJ_OK = PatternFill(start_color='ABEBC6', end_color='ABEBC6', fill_type='solid')       # 未完结宽裕(绿)
CN_FILL = PatternFill(start_color='E8DAEF', end_color='E8DAEF', fill_type='solid')     # 未采纳(淡紫)

# 表头: 理财师, 管户ID, 类型, 距过期天数, 过期日期, 提醒
headers = ['理财师', '管户ID', '类型', '距过期天数', '过期日期', '提醒']
col_widths = [14, 16, 10, 14, 18, 16]
summary_labels = ['未过期待完结总数', '预期完结率', '未逾期未执行数', '今天+1+2+3天', '今天到期']

for c, (h, w) in enumerate(zip(headers, col_widths), 1):
    cell = ws.cell(1, c)
    cell.value = h
    cell.font = HEADER_FONT
    cell.fill = HEADER_FILL
    cell.alignment = CENTER_ALIGN
    cell.border = thin_border
    ws.column_dimensions[get_column_letter(c)].width = w

row = 2
for name in sorted_names:
    recs = records_by_name[name]
    
    # 写明细行
    for rec in recs:
        vals = [rec['name'], rec['cust_id'], rec['type'], rec['days'], rec['expire_date'], rec['remind']]
        for c, val in enumerate(vals, 1):
            cell = ws.cell(row, c)
            cell.value = val
            cell.font = DATA_FONT
            cell.border = thin_border
            if c in [1, 2]:
                cell.alignment = LEFT_ALIGN
            else:
                cell.alignment = CENTER_ALIGN
            
            # 颜色
            if rec['type'] == '未完结':
                d = rec['days']
                if d is not None and d <= 1:
                    cell.fill = WJ_URGENT
                elif d is not None and d <= 3:
                    cell.fill = WJ_WARN
                else:
                    cell.fill = WJ_OK
            else:
                cell.fill = CN_FILL
        row += 1
    
    # 汇总行
    pd = panel_data.get(name, {})
    ed = exec_data.get(name, {})
    
    wj_count = sum(1 for r in recs if r['type'] == '未完结')
    cn_count = sum(1 for r in recs if r['type'] == '未采纳')
    expected_rate = pd.get('预期完结率')
    if expected_rate is not None:
        expected_rate_str = f'{expected_rate:.2%}'
    else:
        expected_rate_str = '-'
    
    summary_vals = [
        name,
        f'未完结{wj_count}条 | 未采纳{cn_count}条',
        '汇总',
        pd.get('未过期待完结总数', 0),
        expected_rate_str,
        pd.get('未逾期未执行数', 0)
    ]
    
    # 第二行汇总信息：今天+1+2+3天、今天到期
    summary_vals2 = [
        '',
        f"今天+1+2+3天: {ed.get('今天+1+2+3天', 0)}",
        '',
        f"今天到期: {ed.get('今天到期', 0)}",
        '',
        ''
    ]
    
    for c, val in enumerate(summary_vals, 1):
        cell = ws.cell(row, c)
        cell.value = val
        cell.font = SUMMARY_FONT
        cell.fill = SUMMARY_FILL
        cell.border = thin_border
        if c in [1, 2]:
            cell.alignment = LEFT_ALIGN
        else:
            cell.alignment = CENTER_ALIGN
    row += 1
    
    for c, val in enumerate(summary_vals2, 1):
        cell = ws.cell(row, c)
        cell.value = val
        cell.font = SUMMARY_FONT
        cell.fill = SUMMARY_FILL
        cell.border = thin_border
        if c in [1, 2]:
            cell.alignment = LEFT_ALIGN
        else:
            cell.alignment = CENTER_ALIGN
    row += 1

# 冻结首行
ws.freeze_panes = 'A2'

print(f"未完结明细表重建完成，共 {row - 2} 行")

# ============================================================
# 3. 保存
# ============================================================
import os
tmp_path = filepath + '.tmp'
wb.save(tmp_path)
try:
    os.replace(tmp_path, filepath)
    print(f"文件已保存: {filepath}")
except PermissionError:
    new_path = filepath.replace('.xlsx', '_v3.xlsx')
    import shutil
    shutil.copy2(tmp_path, new_path)
    os.remove(tmp_path)
    print(f"原文件被占用，已保存到: {new_path}")
    # 也尝试复制到鑫服务.xlsx
    dst = r'C:\Users\喜阅\Desktop\鑫服务.xlsx'
    try:
        shutil.copy2(new_path, dst)
        print(f"已复制到: {dst}")
    except:
        print(f"无法复制到原文件名")