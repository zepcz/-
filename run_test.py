"""模拟launcher生成留痕Word，检查图片是否成功插入"""
import json, re, subprocess, sys
from pathlib import Path

# 用刚才 debug_out.txt 里已解析的 PENDING_OUTPUT（直接从文件读）
with open(r'd:\支付优化\debug_out.txt', encoding='utf-8') as f:
    content = f.read()

m = re.search(r'\[PENDING_OUTPUT\](.*?)\[/PENDING_OUTPUT\]', content, re.DOTALL)
if not m:
    print("未找到PENDING_OUTPUT")
    sys.exit(1)

pd = json.loads(m.group(1))
trace_path = pd.get('trace_path', '')
dr_results_meta = pd.get('all_doctor_results_meta', [])
tmp_img_dir = pd.get('tmp_img_dir', '')

print(f"trace_path: {trace_path}")
print(f"tmp_img_dir: {tmp_img_dir}")
print(f"图片目录存在: {Path(tmp_img_dir).exists() if tmp_img_dir else False}")
print(f"医生数: {len(dr_results_meta)}")

# 调用 generate_trace_report
import os, sys
sys.path.insert(0, r'd:\支付优化\payment_checker')
from report_docx import generate_trace_report
from datetime import datetime

out_path = str(Path(trace_path).parent / f'TEST_留痕_{datetime.now().strftime("%H%M%S")}.docx')
print(f"\n生成到: {out_path}")

try:
    generate_trace_report(
        archive_name='3月支付材料.zip',
        audit_time=datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
        all_doctor_results=dr_results_meta,
        output_path=out_path,
        images_output_dir=tmp_img_dir,
    )
    print("生成成功！")
    
    # 验证图片数量
    from docx import Document
    doc = Document(out_path)
    rels = doc.part.rels
    img_rels = [r for r in rels.values() if 'image' in r.reltype]
    print(f"文档内嵌图片数: {len(img_rels)} 个")
    sz = Path(out_path).stat().st_size
    print(f"文件大小: {sz:,} bytes")
    
    if len(img_rels) > 0:
        print("===== SUCCESS：图片插入正常！=====")
    else:
        print("===== FAIL：图片还是0个 =====")
except Exception as e:
    import traceback
    print(f"失败: {e}")
    traceback.print_exc()
