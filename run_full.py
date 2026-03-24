import sys, json, subprocess
from pathlib import Path

result = subprocess.run(
    [sys.executable, r'payment_checker\payment_checker.py', r'3月支付材料.zip'],
    capture_output=True, text=True, encoding='utf-8', errors='replace',
    cwd=r'd:\支付优化'
)
stdout = result.stdout
stderr = result.stderr

idx1 = stdout.find('[PENDING_OUTPUT]')
idx2 = stdout.find('[/PENDING_OUTPUT]')
print('返回码:', result.returncode)
print('PENDING_OUTPUT 找到:', idx1 >= 0, idx2 >= 0)

if idx1 >= 0 and idx2 >= 0:
    json_str = stdout[idx1+16:idx2]
    data = json.loads(json_str)
    print('output_dir:', data.get('output_dir'))
    print('img_dir:', data.get('img_dir'))
    img_dir = Path(data.get('img_dir', ''))
    if img_dir.exists():
        imgs = list(img_dir.iterdir())
        print(f'图片数量: {len(imgs)}')
        for f in imgs[:5]:
            print(f'  {f.name}')
    else:
        print('图片目录不存在！')
    with open(r'd:\支付优化\pending_data.json', 'w', encoding='utf-8') as f:
        json.dump(data, f, ensure_ascii=False)
    print('数据已写入 pending_data.json')
else:
    print('STDERR:', stderr[-500:])
    print('STDOUT 末尾:', stdout[-500:])
