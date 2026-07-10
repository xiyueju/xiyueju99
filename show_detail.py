# -*- coding: utf-8 -*-
import openpyxl
from datetime import datetime, timedelta
import sys

sys.stdout.reconfigure(encoding='utf-8')

wb = openpyxl.load_workbook(r'C:\Users\喜阅\Desktop\鑫服务.xlsx', data_only=True)
ws = wb['Sheet1']

advisor_col = 3
status_col = 9
overdue_col = 7
group_col = 2
customer_id_col = 4

today = datetime(2026, 7, 5)
target_group = 'A2-A3组_宝珠组'

unfinished_details = {}

for r in range(2, ws.max_row + 1):
    group = ws.cell(r, group_col).value
    if group != target_group:
        continue

    status = ws.cell(r, status_col).value

    if status and '未完结-当前时间在指定时间内' in status:
        advisor = ws.cell(r, advisor_col).value
        overdue_date = ws.cell(r, overdue_col).value
        customer_id = ws.cell(r, customer_id_col).value

        if not advisor:
            advisor = '未知'

        if overdue_date and isinstance(overdue_date, datetime):
            diff = (overdue_date.date() - today.date()).days
            if advisor not in unfinished_details:
                unfinished_details[advisor] = []
            unfinished_details[advisor].append({
                'customer_id': customer_id,
                'overdue_date': overdue_date,
                'diff_days': diff
            })

print("=" * 80)
print("未完结明细（未完结且未逾期）")
print("=" * 80)
print(f"{'理财师':<10} {'管户ID':<15} {'距过期天数':<10} {'过期日期':<12} {'提醒'}")
print("-" * 80)

total_count = 0
for advisor in sorted(unfinished_details.keys()):
    details = unfinished_details[advisor]
    details_sorted = sorted(details, key=lambda x: x['diff_days'])
    for item in details_sorted:
        print(f"{advisor:<10} {item['customer_id']:<15} {item['diff_days']:<10} {item['overdue_date'].strftime('%Y-%m-%d'):<12} {'请及时完结！'}")
        total_count += 1

print("-" * 80)
print(f"总计: {total_count} 条未完结未逾期记录")
print()
print("注：以上客户为未完结且未逾期，请提醒理财师及时完结")