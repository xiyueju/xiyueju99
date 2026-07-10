import shutil, os
src = r'C:\Users\喜阅\Desktop\鑫服务_temp.xlsx'
dst = r'C:\Users\喜阅\Desktop\鑫服务.xlsx'
try:
    shutil.copy2(src, dst)
    os.remove(src)
    result = 'SUCCESS'
except Exception as e:
    result = 'FAILED: ' + str(e)
f = open(os.path.join(os.getcwd(), 'copy_result.txt'), 'w')
f.write(result + '\n')
f.write('temp exists: ' + str(os.path.exists(src)) + '\n')
f.write('dst size: ' + str(os.path.getsize(dst)) + '\n')
f.close()