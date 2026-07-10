import openpyxl
import os

filepath = os.path.join(os.environ['USERPROFILE'], 'Desktop', '鑫服务_modified_v3.xlsx')
wb = openpyxl.load_workbook(filepath)

old_name = '今天+1+2+3天'
new_name = '今天+未来3日将逾期'
count = 0

for ws in wb.worksheets:
    for r in range(1, ws.max_row + 1):
        for c in range(1, ws.max_column + 1):
            cell = ws.cell(r, c)
            if cell.value and isinstance(cell.value, str) and old_name in cell.value:
                cell.value = cell.value.replace(old_name, new_name)
                count += 1

new_path = filepath.replace('_v3.xlsx', '_v4.xlsx')
wb.save(new_path)
print(f'已替换 {count} 处，保存到 {new_path}')

# 也保存一份为鑫服务.xlsx
dst = os.path.join(os.environ['USERPROFILE'], 'Desktop', '鑫服务.xlsx')
try:
    import shutil
    shutil.copy2(new_path, dst)
    print(f'已复制到 {dst}')
except PermissionError:
    print(f'原文件被占用，无法覆盖')