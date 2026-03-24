"""直接测试：往Word里插图片"""
from pathlib import Path
from docx import Document
from docx.shared import Cm

base = Path('d:/支付优化')

# 找留痕docx
trace_files = sorted(base.rglob('留痕*.docx'))
# 找图片（直接用执业证 jpg）
img_files = sorted((base / '3月支付材料' / '01.医师执业证').glob('*.jpg'))

print('=== 留痕docx ===')
for f in trace_files:
    print(f'  {f}  ({f.stat().st_size} bytes)')

print('\n=== 图片 ===')
for f in img_files[:5]:
    print(f'  {f}')

if not trace_files:
    print('没有留痕docx，先创建一个测试用的')
    doc = Document()
    doc.add_paragraph('测试留痕凭证')
    tp = base / '20260317' / '测试留痕.docx'
    doc.save(str(tp))
    trace_files = [tp]

if not img_files:
    print('没找到图片')
    exit(1)

trace_path = trace_files[0]
img_path = img_files[0]

print(f'\n=== 往 {trace_path.name} 插入 {img_path.name} ===')

doc = Document(str(trace_path))

# 插图
para = doc.add_paragraph()
para.add_run().add_picture(str(img_path), width=Cm(8))

out = trace_path.parent / ('TEST_' + trace_path.name)
doc.save(str(out))

# 验证
doc2 = Document(str(out))
rels = doc2.part.rels
img_rels = [r for r in rels.values() if 'image' in r.reltype]
print(f'保存成功: {out}')
print(f'文档内嵌图片数: {len(img_rels)} 个')
print('===== 插图测试通过! =====')
