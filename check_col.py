# -*- coding: utf-8 -*-
import openpyxl
import sys
sys.stdout.reconfigure(encoding='utf-8')

wb = openpyxl.load_workbook(r'C:\Users\喜阅\Desktop\鑫服务.xlsx', data_only=True)
ws = wb.active

print(f"列数: {ws.max_column}, 行数: {ws.max_row}")
print()

# 打印前5行的所有列名
for r in range(1, 6):
    print(f"第{r}行:")
    for c in range(1, ws.max_column + 1):
        val = ws.cell(r, c).value
        if val:
            print(f"  列{c}: {val}")
    print()