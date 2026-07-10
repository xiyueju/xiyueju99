import openpyxl
from openpyxl.styles import PatternFill, numbers
from datetime import datetime, date
from collections import defaultdict
import copy

# ============================================================
# 加载工作簿
# ============================================================
filepath = r'C:\Users\喜阅\Desktop\鑫服务.xlsx'
wb = openpyxl.load_workbook(filepath)

# 定义颜色
PINK_FILL = PatternFill(start_color='FFC0CB', end_color='FFC0CB', fill_type='solid')  # 粉红色
LIGHT_YELLOW_FILL = PatternFill(start_color='FFFFE0', end_color='FFFFE0', fill_type='solid')  # 浅黄色
LIGHT_GREEN_FILL = PatternFill(start_color='90EE90', end_color='90EE90', fill_type='solid')  # 浅绿色

today = date(2026, 7, 5)

# ============================================================
# 1. 读取源数据用于后续计算
# ============================================================

# 1a. 读取鑫服务完结底表-分板，计算每个理财师的未过期待完结数
ws_wj = wb['鑫服务完结底表-分板']
wj_not_expired_pending = defaultdict(int)  # 理财师 -> 未过期待完结数
for r in range(2, ws_wj.max_row + 1):
    name = ws_wj.cell(r, 3).value  # C: 理财师名称
    status = ws_wj.cell(r, 9).value  # I: 完结状态
    expire_date_val = ws_wj.cell(r, 7).value  # G: 逾期日期
    
    if name and status and '未完结' in str(status):
        # 判断未过期：逾期日期 > today
        is_not_expired = False
        if isinstance(expire_date_val, datetime):
            is_not_expired = expire_date_val.date() > today
        elif isinstance(expire_date_val, date):
            is_not_expired = expire_date_val > today
        elif expire_date_val and str(expire_date_val) != 'null':
            try:
                dt = datetime.strptime(str(expire_date_val), '%Y-%m-%d %H:%M:%S')
                is_not_expired = dt.date() > today
            except:
                pass
        
        if is_not_expired:
            wj_not_expired_pending[name] += 1

print(f"完结底表 - 未过期待完结统计完成，共 {len(wj_not_expired_pending)} 位理财师有未过期待完结记录")

# 1b. 读取鑫服务已完结未采纳底表-分板，计算每个理财师的未过期待采纳数、已采纳数、总数
ws_cn = wb['鑫服务已完结未采纳底表-分板']
cn_not_expired_pending = defaultdict(int)  # 理财师 -> 未过期待采纳数
cn_adopted = defaultdict(int)  # 理财师 -> 已采纳总数
cn_total = defaultdict(int)  # 理财师 -> 总采纳总数
for r in range(2, ws_cn.max_row + 1):
    name = ws_cn.cell(r, 3).value  # C: 理财师名称
    adopted = ws_cn.cell(r, 9).value  # I: 是否采纳求和
    end_date_val = ws_cn.cell(r, 6).value  # F: 最优结束时间
    
    if name:
        cn_total[name] += 1
        if adopted is not None and float(adopted) == 1:
            cn_adopted[name] += 1
        
        # 未过期待采纳：是否采纳求和=0 且 最优结束时间 > today
        if adopted is not None and float(adopted) == 0:
            is_not_expired = False
            if isinstance(end_date_val, datetime):
                is_not_expired = end_date_val.date() > today
            elif isinstance(end_date_val, date):
                is_not_expired = end_date_val > today
            elif end_date_val and str(end_date_val) != 'null':
                try:
                    dt = datetime.strptime(str(end_date_val), '%Y-%m-%d %H:%M:%S')
                    is_not_expired = dt.date() > today
                except:
                    pass
            
            if is_not_expired:
                cn_not_expired_pending[name] += 1

print(f"未采纳底表 - 统计完成，共 {len(cn_total)} 位理财师有记录")

# ============================================================
# 2. 修改鑫服务分数总览-面板 sheet
# ============================================================
ws = wb['鑫服务分数总览-面板']
max_row = ws.max_row  # 41

# --- 2a. 先处理列格式和表头颜色（在插入列之前，原始列位置） ---

# 水位分(E列=5): 数据保留两位小数，表头粉红色
for r in range(3, max_row + 1):
    cell = ws.cell(r, 5)
    if cell.value is not None and isinstance(cell.value, (int, float)):
        cell.number_format = '0.00'
ws.cell(2, 5).fill = PINK_FILL  # E2表头

# 鑫服务时机标化分(F列=6): 表头粉红色
ws.cell(2, 6).fill = PINK_FILL

# 中立客观分(K列=11): 表头粉红色
ws.cell(2, 11).fill = PINK_FILL

# 完结率(I列=9): 保留2位小数+百分比，表头浅黄色
for r in range(3, max_row + 1):
    cell = ws.cell(r, 9)
    if cell.value is not None and isinstance(cell.value, (int, float)):
        cell.number_format = '0.00%'
ws.cell(2, 9).fill = LIGHT_YELLOW_FILL

# 要点平均采纳率(J列=10): 百分比+2位小数，表头浅黄色
for r in range(3, max_row + 1):
    cell = ws.cell(r, 10)
    if cell.value is not None and isinstance(cell.value, (int, float)):
        cell.number_format = '0.00%'
ws.cell(2, 10).fill = LIGHT_YELLOW_FILL

# 执行率(N列=14): 保留2位小数+百分比，表头浅黄色
for r in range(3, max_row + 1):
    cell = ws.cell(r, 14)
    if cell.value is not None and isinstance(cell.value, (int, float)):
        cell.number_format = '0.00%'
ws.cell(2, 14).fill = LIGHT_YELLOW_FILL

print("原始列格式和表头颜色设置完成")

# --- 2b. 插入新列（从右到左插入，避免列号错位） ---

# Step 1: 在原M列(动作总数,col=13)后插入2列 → insert at col 14
ws.insert_cols(14, 2)
# 新列位置: col 14 = 中立客观未逾期未执行数, col 15 = 预期中立客观完结率
# 原N(执行率)从14→16

# Step 2: 在原J列(要点平均采纳率,col=10)后插入2列 → insert at col 11
ws.insert_cols(11, 2)
# 新列位置: col 11 = 未过期待采纳总数, col 12 = 鑫服务时机预期采纳率
# 原K(中立客观分)从11→13, 原L→14, 原M→15, 上面新列→16,17, 原N→18

# Step 3: 在原H列(时机总数,col=8)后插入2列 → insert at col 9
ws.insert_cols(9, 2)
# 新列位置: col 9 = 鑫服务时机未过期待完结总数, col 10 = 鑫服务时机预期完结率
# 原I(完结率)从9→11, 原J→12, 上面新列→13,14, 原K→15, 原L→16, 原M→17, 上面新列→18,19, 原N→20

print("6列插入完成")

# --- 2c. 最终列布局 ---
# Col 1=A(团队中文名称), 2=B(分组中文名称), 3=C(虚拟小组名称), 4=D(理财师名称)
# Col 5=E(水位分), 6=F(服务时机标化分), 7=G(时机完成数), 8=H(时机总数)
# Col 9=鑫服务时机未过期待完结总数 (NEW)
# Col 10=鑫服务时机预期完结率 (NEW)
# Col 11=完结率(原I)
# Col 12=要点平均采纳率(原J)
# Col 13=未过期待采纳总数 (NEW)
# Col 14=鑫服务时机预期采纳率 (NEW)
# Col 15=中立客观分(原K)
# Col 16=动作执行数(原L)
# Col 17=动作总数(原M)
# Col 18=中立客观未逾期未执行数 (NEW)
# Col 19=预期中立客观完结率 (NEW)
# Col 20=执行率(原N)

# --- 2d. 设置新列的表头和Row1分组头 ---

# Row 1 分组头
ws.cell(1, 9).value = '鑫服务时机'
ws.cell(1, 10).value = '鑫服务时机'
ws.cell(1, 13).value = '鑫服务时机'
ws.cell(1, 14).value = '鑫服务时机'
ws.cell(1, 18).value = '中立客观'
ws.cell(1, 19).value = '中立客观'

# Row 2 表头
ws.cell(2, 9).value = '鑫服务时机未过期待完结总数'
ws.cell(2, 10).value = '鑫服务时机预期完结率'
ws.cell(2, 13).value = '未过期待采纳总数'
ws.cell(2, 14).value = '鑫服务时机预期采纳率'
ws.cell(2, 18).value = '中立客观未逾期未执行数'
ws.cell(2, 19).value = '预期中立客观完结率'

# 设置表头颜色
for col in [9, 10, 13, 14, 18, 19]:
    ws.cell(2, col).fill = LIGHT_GREEN_FILL

# 设置新列的数字格式
# col 10: 鑫服务时机预期完结率 → 百分比 2位小数
# col 14: 鑫服务时机预期采纳率 → 百分比 2位小数
# col 19: 预期中立客观完结率 → 百分比 2位小数

# --- 2e. 填充数据行(行3到max_row) ---
for r in range(3, max_row + 1):
    name = ws.cell(r, 4).value  # D列: 理财师名称
    
    # 时机完成数(col7) 和 时机总数(col8)
    g_val = ws.cell(r, 7).value  # 时机完成数
    h_val = ws.cell(r, 8).value  # 时机总数
    
    # Col 9: 鑫服务时机未过期待完结总数
    not_expired_pending = wj_not_expired_pending.get(name, 0) if name else 0
    # 对于汇总行（理财师名称为None的特殊行），需要特殊处理
    if name is None:
        # 汇总行：计算所有理财师的总和
        not_expired_pending = sum(wj_not_expired_pending.values())
    ws.cell(r, 9).value = not_expired_pending
    
    # Col 10: 鑫服务时机预期完结率 = (时机完成数 + 未过期待完结总数) / 时机总数
    if h_val and isinstance(h_val, (int, float)) and h_val > 0:
        complete = g_val if g_val and isinstance(g_val, (int, float)) else 0
        ws.cell(r, 10).value = (complete + not_expired_pending) / h_val
        ws.cell(r, 10).number_format = '0.00%'
    else:
        ws.cell(r, 10).value = None
    
    # Col 13: 未过期待采纳总数
    cn_pending = cn_not_expired_pending.get(name, 0) if name else 0
    if name is None:
        cn_pending = sum(cn_not_expired_pending.values())
    ws.cell(r, 13).value = cn_pending
    
    # Col 14: 鑫服务时机预期采纳率 = (已采纳总数 + 未过期待采纳总数) / 总采纳总数
    adopted_count = cn_adopted.get(name, 0) if name else sum(cn_adopted.values())
    total_count = cn_total.get(name, 0) if name else sum(cn_total.values())
    if total_count > 0:
        ws.cell(r, 14).value = (adopted_count + cn_pending) / total_count
        ws.cell(r, 14).number_format = '0.00%'
    else:
        ws.cell(r, 14).value = None
    
    # Col 18: 中立客观未逾期未执行数（中立客观-分板 sheet 为空，暂填0）
    ws.cell(r, 18).value = 0
    
    # Col 19: 预期中立客观完结率 = (动作执行数 + 未逾期未执行数) / 动作总数
    l_val = ws.cell(r, 16).value  # 动作执行数
    m_val = ws.cell(r, 17).value  # 动作总数
    if m_val and isinstance(m_val, (int, float)) and m_val > 0:
        executed = l_val if l_val and isinstance(l_val, (int, float)) else 0
        ws.cell(r, 19).value = (executed + 0) / m_val  # 未逾期未执行数=0
        ws.cell(r, 19).number_format = '0.00%'
    else:
        ws.cell(r, 19).value = None

print("数据填充完成")

# ============================================================
# 3. 创建新sheet: 鑫服务待执行明细表（来自图片数据）
# ============================================================
ws_pic = wb.create_sheet('鑫服务待执行明细表')

headers = ['理财师', '总时机数', '已完结', '已逾期', '未完结', '今天+1+2+3天', '今天到期', '1天后', '2天后', '3天后', '本周到期', '昨日激活', '本周激活', '季度持仓总激活', '季度持仓已完结', '季度持仓未完结']

# 写入表头
for c, h in enumerate(headers, 1):
    ws_pic.cell(1, c).value = h

# 写入数据
data = [
    ['李梦颖', 141, 106, 20, 15, 12, 0, 7, 5, 0, 0, 0, 135, 6, 1, 2],
    ['李波', 87, 71, 6, 10, 7, 0, 3, 1, 3, 0, 1, 81, 14, 2, 7],
    ['赵南南', 136, 122, 6, 8, 6, 0, 3, 1, 2, 0, 0, 128, 6, 2, 2],
    ['傅昕龙', 147, 124, 10, 13, 6, 0, 2, 2, 2, 0, 0, 136, 4, 0, 3],
    ['王龙兵', 152, 131, 14, 7, 5, 0, 3, 1, 1, 0, 4, 151, 5, 0, 4],
    ['张玲玲', 10, 4, 1, 5, 5, 0, 1, 1, 3, 0, 0, 9, 1, 1, 0],
    ['徐文杰', 101, 87, 7, 7, 4, 2, 2, 0, 1, 2, 0, 91, 18, 6, 5],
    ['李治', 83, 66, 13, 4, 4, 0, 2, 1, 1, 0, 0, 82, 1, 0, 1],
    ['姜晨琛', 45, 35, 5, 5, 4, 1, 2, 0, 2, 0, 1, 39, 8, 1, 4],
    ['吉正阳', 79, 66, 9, 4, 4, 0, 2, 0, 2, 0, 0, 71, 15, 9, 2],
    ['黄东明', 34, 26, 5, 3, 3, 0, 2, 1, 0, 0, 0, 31, 3, 2, 0],
    ['谢磊', 52, 44, 1, 7, 3, 0, 1, 1, 1, 0, 2, 49, 4, 1, 2],
    ['夏旺旺', 65, 58, 4, 3, 3, 0, 0, 3, 0, 0, 0, 65, 2, 0, 2],
    ['邓家豪', 92, 75, 14, 3, 3, 0, 2, 1, 0, 0, 0, 85, 8, 2, 1],
    ['万成隆', 119, 110, 2, 7, 3, 0, 1, 2, 0, 1, 0, 116, 6, 3, 2],
    ['张璐', 40, 35, 2, 3, 3, 0, 0, 2, 1, 0, 2, 38, 1, 0, 1],
    ['胡书嘉', 39, 32, 2, 5, 3, 0, 1, 0, 2, 0, 3, 39, 1, 0, 1],
    ['黄廷霖', 91, 77, 4, 10, 3, 0, 0, 2, 1, 0, 0, 87, 9, 0, 5],
    ['刘金玉', 72, 69, 1, 2, 2, 0, 0, 1, 1, 0, 0, 71, 3, 3, 0],
    ['刘宇欣', 19, 10, 1, 8, 2, 0, 2, 0, 0, 0, 0, 18, 2, 1, 1],
    ['韩宝珠', 22, 12, 3, 7, 2, 0, 2, 0, 0, 0, 0, 18, 1, 0, 1],
    ['赵凤帅', 102, 93, 4, 5, 2, 0, 2, 0, 0, 0, 0, 98, 2, 0, 1],
    ['余炼', 113, 100, 9, 4, 2, 0, 1, 1, 0, 0, 0, 108, 4, 0, 0],
    ['谢晓杰', 150, 130, 19, 1, 1, 0, 1, 0, 0, 0, 0, 131, 17, 8, 0],
    ['杜雯馨', 111, 108, 1, 2, 1, 0, 0, 1, 0, 0, 0, 111, 3, 2, 1],
    ['郝润田', 56, 53, 1, 2, 1, 0, 0, 0, 0, 0, 0, 56, 2, 1, 1],
    ['梁圣喜', 118, 113, 2, 3, 1, 0, 0, 0, 0, 0, 0, 115, 1, 1, 0],
    ['胡佩佩', 140, 122, 16, 2, 0, 0, 0, 0, 0, 0, 2, 133, 4, 1, 1],
    ['合计', 2416, 2079, 182, 155, 95, 3, 39, 28, 25, 3, 15, 2292, 151, 47, 50],
]

for ri, row in enumerate(data, 2):
    for ci, val in enumerate(row, 1):
        ws_pic.cell(ri, ci).value = val

print("鑫服务待执行明细表 创建完成")

# ============================================================
# 4. 创建新sheet: 未完结明细表（来自鑫服务完结底表-分板筛选未完结记录）
# ============================================================
ws_unc = wb.create_sheet('未完结明细表')

# 从完结底表筛选完结状态含"未完结"的记录
unc_headers = ['团队中文名称', '分组中文名称', '理财师名称', '管户唯一ID', '服务时机名称', 
               '节点开始时间', '逾期日期', '最早完结日期', '完结状态', '激活时间', '激活日期', '是否完成求和']

# 写入表头
for c, h in enumerate(unc_headers, 1):
    ws_unc.cell(1, c).value = h

# 筛选并写入数据
unc_row = 2
for r in range(2, ws_wj.max_row + 1):
    status = ws_wj.cell(r, 9).value  # I: 完结状态
    if status and '未完结' in str(status):
        for c in range(1, 13):  # A-L
            ws_unc.cell(unc_row, c).value = ws_wj.cell(r, c).value
        unc_row += 1

print(f"未完结明细表 创建完成，共 {unc_row - 2} 条未完结记录")

# ============================================================
# 5. 保存
# ============================================================
import os
base, ext = os.path.splitext(filepath)
new_filepath = base + '_modified' + ext
try:
    wb.save(filepath)
    print(f"文件已保存: {filepath}")
except PermissionError:
    wb.save(new_filepath)
    print(f"原文件被占用，已保存到: {new_filepath}")