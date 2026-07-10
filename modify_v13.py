import openpyxl
from openpyxl.cell.text import InlineFont, RichText
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from datetime import datetime
import re

src = r'C:\Users\喜阅\Desktop\鑫服务.xlsx'
dst = r'C:\Users\喜阅\Desktop\鑫服务.xlsx'

wb = openpyxl.load_workbook(src)
today_str = datetime.now().strftime('%m%d')

LIGHT_BLUE_TAB = 'ADD8E6'

# ============================================================
# Rebuild 日度公示汇总表0706 with rich text and removed fields
# ============================================================
old_name = '日度公示汇总表' + today_str
if old_name in wb.sheetnames:
    del wb[old_name]

ws_summary = wb['未完结明细表' + today_str]

financier_data = []
for r in range(2, ws_summary.max_row + 1):
    col_c = ws_summary.cell(r, 3).value
    if col_c == '汇总':
        col_a = ws_summary.cell(r, 1).value
        col_b = str(ws_summary.cell(r, 2).value) if ws_summary.cell(r, 2).value else ''
        if not col_a:
            continue
        name = str(col_a)

        ww = re.search(r'未完结(\d+)条', col_b)
        byq = re.search(r'本月逾期(\d+)条', col_b)
        wwxg = re.search(r'未完结可做功(\d+)条', col_b)
        wcn = re.search(r'未采纳(\d+)条', col_b)

        ww_val = ww.group(1) if ww else '0'
        byq_val = byq.group(1) if byq else '0'
        wwxg_val = wwxg.group(1) if wwxg else '0'
        wcn_val = wcn.group(1) if wcn else '0'

        row2_b = str(ws_summary.cell(r + 1, 2).value) if ws_summary.cell(r + 1, 2).value else ''
        yq3 = re.search(r'今天\+未来3日将逾期:\s*(\d+)', row2_b)
        dq = re.search(r'今天到期:\s*(\d+)', row2_b)
        yq3_val = yq3.group(1) if yq3 else '0'
        dq_val = dq.group(1) if dq else '0'

        # Removed: 未过期待完结总数, 预期完结率, 未逾期未执行数
        # Build rich text parts
        # Normal font
        nf = Font(name='微软雅黑', size=10)
        # Highlight font: bold + eye-catching but not harsh color (deep teal)
        hf = Font(name='微软雅黑', size=10, bold=True, color='2E86C1')

        # Build rich text: normal + highlighted segments
        # "未完结X条，本月逾期Y条，" (normal) + "未完结可做功Z条" (bold) + "，" (normal)
        # + "未采纳W条" (bold) + "；" (normal)
        # + "今天+未来3日将逾期N条" (bold) + "，" (normal)
        # + "今日到期M条" (bold)

        parts = [
            (f'未完结{ww_val}条，本月逾期{byq_val}条，', nf),
            (f'未完结可做功{wwxg_val}条', hf),
            (f'，', nf),
            (f'未采纳{wcn_val}条', hf),
            (f'；', nf),
            (f'今天+未来3日将逾期{yq3_val}条', hf),
            (f'，', nf),
            (f'今日到期{dq_val}条', hf),
        ]

        rich_text = RichText(
            [InlineFont(r=part[0], font=part[1]) for part in parts]
        )

        financier_data.append({
            'name': name,
            'wwxg': int(wwxg_val),
            'rich_text': rich_text,
        })

# Sort by 未完结可做功 descending
financier_data.sort(key=lambda x: x['wwxg'], reverse=True)

# Create sheet
ws_new = wb.create_sheet('日度公示汇总表' + today_str)
ws_new.sheet_properties.tabColor = LIGHT_BLUE_TAB

thin_border = Border(
    left=Side(style='thin'), right=Side(style='thin'),
    top=Side(style='thin'), bottom=Side(style='thin')
)
normal_font = Font(name='微软雅黑', size=10)
header_font = Font(name='微软雅黑', size=11, bold=True)

headers = ['序号', '理财师', '日期', '汇总信息']
for c, h in enumerate(headers, 1):
    cell = ws_new.cell(1, c)
    cell.value = h
    cell.font = header_font
    cell.alignment = Alignment(horizontal='center', vertical='center')
    cell.border = thin_border

for i, data in enumerate(financier_data, 1):
    r = i + 1

    ws_new.cell(r, 1).value = str(i)
    ws_new.cell(r, 1).font = normal_font
    ws_new.cell(r, 1).alignment = Alignment(horizontal='center', vertical='top')
    ws_new.cell(r, 1).border = thin_border

    ws_new.cell(r, 2).value = data['name']
    ws_new.cell(r, 2).font = normal_font
    ws_new.cell(r, 2).alignment = Alignment(horizontal='center', vertical='top')
    ws_new.cell(r, 2).border = thin_border

    ws_new.cell(r, 3).value = datetime.now().strftime('%Y-%m-%d')
    ws_new.cell(r, 3).font = normal_font
    ws_new.cell(r, 3).alignment = Alignment(horizontal='center', vertical='top')
    ws_new.cell(r, 3).border = thin_border

    ws_new.cell(r, 4).value = data['rich_text']
    ws_new.cell(r, 4).alignment = Alignment(wrap_text=True, vertical='top')
    ws_new.cell(r, 4).border = thin_border
    ws_new.row_dimensions[r].height = 35

ws_new.column_dimensions['A'].width = 6
ws_new.column_dimensions['B'].width = 12
ws_new.column_dimensions['C'].width = 12
ws_new.column_dimensions['D'].width = 55

print(f'Done: created 日度公示汇总表{today_str} with {len(financier_data)} rows')

# Save
try:
    wb.save(dst)
    print(f'Saved to {dst}')
except PermissionError:
    alt = r'C:\Users\喜阅\Desktop\鑫服务_temp.xlsx'
    wb.save(alt)
    print(f'PERMISSION ERROR. Saved to {alt}')
except Exception as e:
    print(f'Error: {e}')