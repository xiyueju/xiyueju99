# -*- coding: utf-8 -*-
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment
from datetime import datetime, timedelta
import sys

sys.stdout.reconfigure(encoding='utf-8')

# 创建新工作簿用于导出
export_wb = openpyxl.Workbook()
export_ws = export_wb.active
export_ws.title = "理财师汇总"

# 浅粉红色填充
pink_fill = PatternFill(start_color="FFD1DC", end_color="FFD1DC", fill_type="solid")

# 表头
headers = ['理财师', '总时机数', '已完结', '已逾期', '未完结', '今天+1+2+3天', '今天', '1天后', '2天后', '3天后', '本周到期', '昨日激活', '本周激活', '季度持仓总激活', '季度持仓已完结', '季度持仓未完结']
# 需要标记粉红色的列索引 (0-based, 从1开始所以是列号)
pink_columns = [5, 6, 7, 12]  # 未完结, 今天+1+2+3天, 今天, 昨日激活

for col_idx, header in enumerate(headers, 1):
    cell = export_ws.cell(1, col_idx, header)
    if col_idx in pink_columns:
        cell.fill = pink_fill

# 读取原始数据
wb = openpyxl.load_workbook(r'C:\Users\喜阅\Desktop\鑫服务.xlsx', data_only=True)
ws = wb['Sheet1']

advisor_col = 3
status_col = 9
overdue_col = 7
group_col = 2
activate_col = 10
timing_col = 5
customer_id_col = 4  # 管户唯一ID

today = datetime(2026, 7, 5)
yesterday = today - timedelta(days=1)
target_group = 'A2-A3组_宝珠组'

weekday = today.weekday()
week_start = today - timedelta(days=weekday)
week_end = week_start + timedelta(days=6)

advisor_data = {}

# 存储未完结未逾期的明细数据
unfinished_details = {}  # {advisor: [(customer_id, overdue_date, diff_days), ...]}

for r in range(2, ws.max_row + 1):
    group = ws.cell(r, group_col).value
    if group != target_group:
        continue

    advisor = ws.cell(r, advisor_col).value
    if not advisor:
        advisor = '未知'

    if advisor not in advisor_data:
        advisor_data[advisor] = {
            'total': 0, 'finished': 0, 'overdue': 0, 'not_finished': 0,
            'expire_today': 0, 'expire_1day': 0, 'expire_2day': 0, 'expire_3day': 0,
            'this_week': 0, 'yesterday_activate': 0, 'this_week_activate': 0,
            'quater_total': 0, 'quater_finished': 0, 'quater_not_finished': 0
        }

    data = advisor_data[advisor]
    data['total'] += 1

    status = ws.cell(r, status_col).value
    timing_name = ws.cell(r, timing_col).value
    is_quater = timing_name and ('对焦' in str(timing_name) or '持仓' in str(timing_name))

    if status and '已完结' in status:
        data['finished'] += 1
        if is_quater:
            data['quater_finished'] += 1

    if status and '未完结-当前时间在指定时间内' in status:
        data['not_finished'] += 1
        if is_quater:
            data['quater_not_finished'] += 1

    if status and '未完结-超过最晚时间' in status:
        data['overdue'] += 1

    # 收集未完结未逾期的明细（用于第二个工作表）
    if status and '未完结-当前时间在指定时间内' in status:
        overdue_date = ws.cell(r, overdue_col).value
        customer_id = ws.cell(r, customer_id_col).value
        if overdue_date and isinstance(overdue_date, datetime):
            diff = (overdue_date.date() - today.date()).days
            if advisor not in unfinished_details:
                unfinished_details[advisor] = []
            unfinished_details[advisor].append({
                'customer_id': customer_id,
                'overdue_date': overdue_date,
                'diff_days': diff
            })

    if status and '未完结' in status:
        overdue_date = ws.cell(r, overdue_col).value
        if overdue_date and isinstance(overdue_date, datetime):
            diff = (overdue_date.date() - today.date()).days

            if status and '未完结-当前时间在指定时间内' in status:
                if diff == 0:
                    data['expire_today'] += 1
                elif diff == 1:
                    data['expire_1day'] += 1
                elif diff == 2:
                    data['expire_2day'] += 1
                elif diff == 3:
                    data['expire_3day'] += 1

                if week_start.date() <= overdue_date.date() <= week_end.date():
                    data['this_week'] += 1

    activate_time = ws.cell(r, activate_col).value
    if activate_time and isinstance(activate_time, datetime):
        if activate_time.date() == yesterday.date():
            data['yesterday_activate'] += 1
        if week_start.date() <= activate_time.date() <= week_end.date():
            data['this_week_activate'] += 1

    if is_quater:
        data['quater_total'] += 1

sorted_advisors = sorted(advisor_data.items(), key=lambda x: x[1]['total'], reverse=True)

print()
print("理财师        总时机数  已完结  已逾期  未完结  今天+1+2+3天  今天  1天后  2天后  3后天  本周到期  昨日激活  本周激活  季度持仓总激活  季度持仓已完结  季度持仓未完结")
print("=" * 165)
print("注：表头【未完结】【今天+1+2+3天】【今天】【昨日激活】标记浅粉红色")

for advisor, data in sorted_advisors:
    future_total = data['expire_today'] + data['expire_1day'] + data['expire_2day'] + data['expire_3day']
    print(f"{advisor:10} {data['total']:6}  {data['finished']:5}  {data['overdue']:5}  {data['not_finished']:5}  {future_total:10}  {data['expire_today']:4}  {data['expire_1day']:4}  {data['expire_2day']:4}  {data['expire_3day']:4}  {data['this_week']:6}  {data['yesterday_activate']:6}  {data['this_week_activate']:6}  {data['quater_total']:10}  {data['quater_finished']:10}  {data['quater_not_finished']:10}")

print("=" * 165)
print(f"{'合计':10} {sum(d['total'] for _, d in advisor_data.items()):6}  {sum(d['finished'] for _, d in advisor_data.items()):5}  {sum(d['overdue'] for _, d in advisor_data.items()):5}  {sum(d['not_finished'] for _, d in advisor_data.items()):5}  {sum(d['expire_today']+d['expire_1day']+d['expire_2day']+d['expire_3day'] for _, d in advisor_data.items()):10}  {sum(d['expire_today'] for _, d in advisor_data.items()):4}  {sum(d['expire_1day'] for _, d in advisor_data.items()):4}  {sum(d['expire_2day'] for _, d in advisor_data.items()):4}  {sum(d['expire_3day'] for _, d in advisor_data.items()):4}  {sum(d['this_week'] for _, d in advisor_data.items()):6}  {sum(d['yesterday_activate'] for _, d in advisor_data.items()):6}  {sum(d['this_week_activate'] for _, d in advisor_data.items()):6}  {sum(d['quater_total'] for _, d in advisor_data.items()):10}  {sum(d['quater_finished'] for _, d in advisor_data.items()):10}  {sum(d['quater_not_finished'] for _, d in advisor_data.items()):10}")
print()
print(f"本周统计日期范围: {week_start.strftime('%Y-%m-%d')} 至 {week_end.strftime('%Y-%m-%d')} (周一到周日)")
print(f"昨日: {yesterday.strftime('%Y-%m-%d')}")

# 导出数据到新工作簿
row_idx = 2
for advisor, data in sorted_advisors:
    future_total = data['expire_today'] + data['expire_1day'] + data['expire_2day'] + data['expire_3day']
    export_ws.cell(row_idx, 1, advisor)
    export_ws.cell(row_idx, 2, data['total'])
    export_ws.cell(row_idx, 3, data['finished'])
    export_ws.cell(row_idx, 4, data['overdue'])
    export_ws.cell(row_idx, 5, data['not_finished'])
    export_ws.cell(row_idx, 6, future_total)
    export_ws.cell(row_idx, 7, data['expire_today'])
    export_ws.cell(row_idx, 8, data['expire_1day'])
    export_ws.cell(row_idx, 9, data['expire_2day'])
    export_ws.cell(row_idx, 10, data['expire_3day'])
    export_ws.cell(row_idx, 11, data['this_week'])
    export_ws.cell(row_idx, 12, data['yesterday_activate'])
    export_ws.cell(row_idx, 13, data['this_week_activate'])
    export_ws.cell(row_idx, 14, data['quater_total'])
    export_ws.cell(row_idx, 15, data['quater_finished'])
    export_ws.cell(row_idx, 16, data['quater_not_finished'])
    row_idx += 1

# 合计行
export_ws.cell(row_idx, 1, '合计')
export_ws.cell(row_idx, 2, sum(d['total'] for _, d in advisor_data.items()))
export_ws.cell(row_idx, 3, sum(d['finished'] for _, d in advisor_data.items()))
export_ws.cell(row_idx, 4, sum(d['overdue'] for _, d in advisor_data.items()))
export_ws.cell(row_idx, 5, sum(d['not_finished'] for _, d in advisor_data.items()))
export_ws.cell(row_idx, 6, sum(d['expire_today']+d['expire_1day']+d['expire_2day']+d['expire_3day'] for _, d in advisor_data.items()))
export_ws.cell(row_idx, 7, sum(d['expire_today'] for _, d in advisor_data.items()))
export_ws.cell(row_idx, 8, sum(d['expire_1day'] for _, d in advisor_data.items()))
export_ws.cell(row_idx, 9, sum(d['expire_2day'] for _, d in advisor_data.items()))
export_ws.cell(row_idx, 10, sum(d['expire_3day'] for _, d in advisor_data.items()))
export_ws.cell(row_idx, 11, sum(d['this_week'] for _, d in advisor_data.items()))
export_ws.cell(row_idx, 12, sum(d['yesterday_activate'] for _, d in advisor_data.items()))
export_ws.cell(row_idx, 13, sum(d['this_week_activate'] for _, d in advisor_data.items()))
export_ws.cell(row_idx, 14, sum(d['quater_total'] for _, d in advisor_data.items()))
export_ws.cell(row_idx, 15, sum(d['quater_finished'] for _, d in advisor_data.items()))
export_ws.cell(row_idx, 16, sum(d['quater_not_finished'] for _, d in advisor_data.items()))

# 标记粉红色列的表头
for col in pink_columns:
    export_ws.cell(1, col).fill = pink_fill

# ========== 创建第二个工作表：未完结明细 ==========
detail_ws = export_wb.create_sheet("未完结明细")

# 表头
detail_headers = ['理财师', '管户ID', '距过期天数', '过期日期', '提醒']
detail_ws.append(detail_headers)

# 按理财师分组填入未完结未逾期明细
total_count = 0
for advisor in sorted(unfinished_details.keys()):
    details = unfinished_details[advisor]
    # 按距过期天数排序（快的在前）
    details_sorted = sorted(details, key=lambda x: x['diff_days'])
    for item in details_sorted:
        detail_ws.append([
            advisor,
            item['customer_id'],
            item['diff_days'],
            item['overdue_date'].strftime('%Y-%m-%d'),
            '请及时完结！'
        ])
        total_count += 1

# 添加统计行
detail_ws.append([])
detail_ws.append([f'总计: {total_count} 条未完结未逾期记录'])

# 提示行
detail_ws.append([])
detail_ws.append(['注：以上客户为未完结且未逾期，请提醒理财师及时完结'])

# 自动调整列宽
for ws in [export_ws, detail_ws]:
    for column in ws.columns:
        max_length = 0
        column_letter = column[0].column_letter
        for cell in column:
            try:
                if cell.value:
                    max_length = max(max_length, len(str(cell.value)))
            except:
                pass
        adjusted_width = min(max_length + 2, 50)
        ws.column_dimensions[column_letter].width = adjusted_width

# 保存文件
output_path = r'C:\Users\喜阅\Desktop\Code fuse\理财师汇总_宝珠组_v3.xlsx'
export_wb.save(output_path)
print(f"\n已导出到: {output_path}")