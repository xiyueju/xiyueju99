import openpyxl
from openpyxl.cell.text import InlineFont, RichText
import inspect

with open('inline_font_info.txt', 'w', encoding='utf-8') as f:
    f.write(str(inspect.signature(InlineFont.__init__)) + '\n')
    f.write(str(InlineFont.__doc__) + '\n')
    # List all attributes
    f.write('\nInlineFont attributes:\n')
    for attr in dir(InlineFont):
        if not attr.startswith('_'):
            f.write(attr + '\n')
    # Try creating one
    f.write('\nTry creating InlineFont:\n')
    try:
        ilf = InlineFont(r='test', font=Font())
        f.write('OK with r + font\n')
    except Exception as e:
        f.write('Failed r+font: ' + str(e) + '\n')
    try:
        ilf = InlineFont(r='test')
        f.write('OK with r only\n')
    except Exception as e:
        f.write('Failed r: ' + str(e) + '\n')
    try:
        ilf = InlineFont(text='test', font=Font())
        f.write('OK with text + font\n')
    except Exception as e:
        f.write('Failed text+font: ' + str(e) + '\n')