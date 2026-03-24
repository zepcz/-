# -*- coding: utf-8 -*-
import sys, os
sys.stdout.reconfigure(encoding='utf-8', errors='replace')
from pathlib import Path
import tempfile
import json

print("=== 1. 查找最新留痕凭证 ===")
root = Path("d:/支付优化")
docx_files = sorted(root.rglob("留痕*.docx"), key=lambda f: f.stat().st_mtime, reverse=True)
for f in docx_files[:5]:
    print(f"  {f}  ({f.stat().st_size} bytes)")

print("\n=== 2. 查找 images 目录 ===")
for d in root.rglob("images"):
    if d.is_dir():
        imgs = list(d.iterdir())
        print(f"  {d}: {len(imgs)} 个文件")
        for img in imgs[:5]:
            print(f"    {img.name}")

print("\n=== 3. 查找系统临时目录中的 pay_imgs_* ===")
tmp = Path(tempfile.gettempdir())
pay_dirs = sorted(tmp.glob("pay_imgs_*"), key=lambda d: d.stat().st_mtime, reverse=True)
for d in pay_dirs[:5]:
    imgs = list(d.rglob("*"))
    print(f"  {d}: {len(imgs)} 个文件")
    for img in imgs[:8]:
        print(f"    {img.name}  ({img.stat().st_size if img.is_file() else 'dir'} bytes)")

print("\n=== 4. 检查最新留痕 Word 里是否有图片关系 ===")
if docx_files:
    try:
        from docx import Document
        latest = docx_files[0]
        doc = Document(str(latest))
        # 统计段落里有多少内联图片
        from docx.oxml.ns import qn
        pics = latest.parent  # 所在目录
        # 检查 word/media 里有多少图片
        import zipfile
        with zipfile.ZipFile(str(latest)) as z:
            media = [n for n in z.namelist() if n.startswith('word/media/')]
            print(f"  Word 文件: {latest.name}")
            print(f"  内嵌图片数量: {len(media)}")
            for m in media[:10]:
                info = z.getinfo(m)
                print(f"    {m}  ({info.file_size} bytes)")
    except Exception as e:
        print(f"  读取 Word 失败: {e}")

print("\n=== 5. 检查最近一次生成 launcher 的错误日志 ===")
log_candidates = sorted(root.rglob("*.log"), key=lambda f: f.stat().st_mtime, reverse=True)
for lf in log_candidates[:3]:
    print(f"  {lf}")
