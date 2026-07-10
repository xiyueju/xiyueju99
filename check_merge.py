# -*- coding: utf-8 -*-
import openpyxl

wb = openpyxl.load_workbook(r'C:\Users\喜阅\Desktop\重点产品.xlsx')

# 三个源sheet
ws1 = wb.worksheets[0]  # 特定资产0703
ws2 = wb.worksheets[1]  # 鑫选0703
ws3 = wb.worksheets[2]  # 重点产品0703
ws_merged = wb.worksheets[3]  # 合并后

with open(r'C:\Users\喜阅\.codefuse\default_project\merge_data.txt', 'w', encoding='utf-8') as f:
    f.write("=== 合并后 前5行数据 ===\n")
    for r in range(1, 6):
        row_data = []
        for c in range(1, 21):
            v = ws_merged.cell(r, c).value
            row_data.append(str(v) if v is not None else "")
        f.write(f"Row {r}: {row_data[:8]}...\n")

    f.write("\n=== 源 Sheet 1 (特定资产0703) 前3行 ===\n")
    for r in range(1, 4):
        row_data = []
        for c in range(1, 6):
            v = ws1.cell(r, c).value
            row_data.append(str(v) if v is not None else "")
        f.write(f"Row {r}: {row_data}\n")

    f.write("\n=== 源 Sheet 2 (鑫选0703) 前3行 ===\n")
    for r in range(1, 4):
        row_data = []
        for c in range(1, 6):
            v = ws2.cell(r, c).value
            row_data.append(str(v) if v is not None else "")
        f.write(f"Row {r}: {row_data}\n")

    f.write("\n=== 源 Sheet 3 (重点产品0703) 前3行 ===\n")
    for r in range(1, 4):
        row_data = []
        for c in range(1, 6):
            v = ws3.cell(r, c).value
            row_data.append(str(v) if v is not None else "")
        f.write(f"Row {r}: {row_data}\n")