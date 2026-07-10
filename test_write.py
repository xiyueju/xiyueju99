import openpyxl, os
try:
    wb = openpyxl.load_workbook(r'C:\Users\喜阅\Desktop\鑫服务.xlsx')
    wb.save(r'C:\Users\喜阅\Desktop\鑫服务_test_w.xlsx')
    sz = os.path.getsize(r'C:\Users\喜阅\Desktop\鑫服务_test_w.xlsx')
    os.remove(r'C:\Users\喜阅\Desktop\鑫服务_test_w.xlsx')
    f = open(os.path.join(os.getcwd(), 'write_test.txt'), 'w')
    f.write('OK size=' + str(sz) + '\n')
    f.write('Sheets: ' + str(wb.sheetnames) + '\n')
    f.close()
except PermissionError:
    f = open(os.path.join(os.getcwd(), 'write_test.txt'), 'w')
    f.write('LOCKED\n')
    f.close()
except Exception as e:
    f = open(os.path.join(os.getcwd(), 'write_test.txt'), 'w')
    f.write('ERR: ' + str(e) + '\n')
    f.close()