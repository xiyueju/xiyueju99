import os

d = os.environ['USERPROFILE'] + '\\Desktop'
with open(os.path.join(d, 'vv3_check.txt'), 'r', encoding='utf-8') as f:
    content = f.read()

# Write to current dir with simple name
with open('vv3_local.txt', 'w', encoding='utf-8') as f:
    f.write(content)
print('Copied')