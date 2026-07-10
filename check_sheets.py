# -*- coding: utf-8 -*-
import openpyxl

wb = openpyxl.load_workbook(r'C:\Users\喜阅\Desktop\重点产品.xlsx')

with open(r'C:\Users\喜阅\.codefuse\default_project\output.txt', 'w', encoding='utf-8') as f:
    for idx, name in enumerate(wb.sheetnames):
        ws = wb[name]
        f.write(f"Sheet {idx}: {name}\n")
        f.write(f"  Rows: {ws.max_row}, Cols: {ws.max_column}\n")

        # 打印表头
        f.write("  Headers: ")
        headers = []
        for c in range(1, min(ws.max_column + 1, 20)):
            v = ws.cell(1, c).value
            if v:
                headers.append(str(v))
        f.write(", ".join(headers) + "\n\n")