import subprocess, sys, json, re
result = subprocess.run(
    [sys.executable, r'd:\支付优化\payment_checker\payment_checker.py', r'd:\支付优化\3月支付材料.zip'],
    capture_output=True, text=True, encoding='utf-8', errors='replace'
)
with open(r'd:\支付优化\debug_out.txt', 'w', encoding='utf-8') as f:
    f.write("RETURNCODE: " + str(result.returncode) + "\n")
    f.write("=== STDERR ===\n")
    f.write(result.stderr[-2000:] if result.stderr else "(空)")
    f.write("\n=== STDOUT关键行 ===\n")
    for line in result.stdout.splitlines():
        if any(k in line for k in ['图片目录', '迁移', 'PENDING', 'images', 'Error', '[信息]', 'Traceback']):
            f.write(line + "\n")
    # 检查PENDING_OUTPUT
    m = re.search(r'\[PENDING_OUTPUT\](.*?)\[/PENDING_OUTPUT\]', result.stdout, re.DOTALL)
    if m:
        raw = m.group(1)
        f.write(f"\nPENDING_OUTPUT JSON长度: {len(raw)}\n")
        try:
            d = json.loads(raw)
            f.write(f"JSON解析成功\n")
            f.write(f"tmp_img_dir: {d.get('tmp_img_dir')}\n")
            meta = d.get('all_doctor_results_meta', [])
            f.write(f"医生数: {len(meta)}\n")
            for dr in meta:
                name = dr.get('doctor_name', '?')
                sig = dr.get('sig_info', {})
                for key, val in sig.items():
                    if isinstance(val, dict) and val.get('image_path'):
                        ip = val['image_path']
                        f.write(f"  {name}/{key}: {ip} [存在:{__import__('pathlib').Path(ip).exists()}]\n")
                    if isinstance(val, list):
                        for item in val:
                            if isinstance(item, dict) and item.get('image_path'):
                                ip = item['image_path']
                                f.write(f"  {name}/{key}[]: {ip} [存在:{__import__('pathlib').Path(ip).exists()}]\n")
                            if isinstance(item, dict):
                                for p in item.get('signature_images', []):
                                    f.write(f"  {name}/{key}[] sig: {p} [存在:{__import__('pathlib').Path(p).exists()}]\n")
                    if isinstance(val, dict):
                        for p in val.get('signature_images', []):
                            f.write(f"  {name}/{key} sig: {p} [存在:{__import__('pathlib').Path(p).exists()}]\n")
        except Exception as e:
            f.write(f"JSON解析失败: {e}\n")
            f.write(f"前300: {raw[:300]}\n")
    else:
        f.write("\n未找到PENDING_OUTPUT\n")

print("写入完成")
