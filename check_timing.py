# -*- coding: utf-8 -*-
import openpyxl
import sys
sys.stdout.reconfigure(encoding='utf-8')

wb = openpyxl.load_workbook(r'C:\Users\喜阅\Desktop\鑫服务.xlsx', data_only=True)
ws = wb.active

timing_col = 5
status_col = 9

# 收集所有不同的服务时机名称
timing_names = set()
quater_timings = set()

for r in range(2, ws.max_row + 1):
    timing = ws.cell(r, timing_col).value
    status = ws.cell(r, status_col).value
    if timing:
        timing_names.add(str(timing))
        if '对焦' in str(timing) or '持仓' in str(timing):
            quater_timings.add(str(timing))

print("所有包含'对焦'或'持仓'的服务时机名称:")
for t in sorted(quater_timings):
    print(f"  - {t}")

print()
print(f"总共有 {len(quater_timings)} 种季度持仓相关的服务时机")
print(f"总共有 {len(timing_names)} 种不同的服务时机")