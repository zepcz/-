f = open(r'D:\支付优化\payment_checker\signature_checker.py', 'rb')
raw = f.read()
f.close()
print('total bytes:', len(raw))
print('bom:', raw[:4].hex())
lines = raw.split(b'\n')
print('total lines:', len(lines))
for i in range(260, 276):
    if i < len(lines):
        print(f'line {i+1}: {repr(lines[i][:120])}')
