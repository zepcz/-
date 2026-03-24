# -*- coding: utf-8 -*-
"""测试 parse_voucher_filename 函数"""
from payment_checker import parse_voucher_filename

cases = [
    # (文件名, 期望doctor, 期望patient, 期望visit_type)
    ("叶力夏提-阿德力别克-张丽泰-v0.pdf",   "叶力夏提-阿德力别克", "张丽泰", "V0"),
    ("叶力夏提-阿德力别克-张丽泰-V1.pdf",   "叶力夏提-阿德力别克", "张丽泰", "V1"),
    ("叶力夏提·阿德力别克-张丽泰-v0.pdf",   "叶力夏提·阿德力别克","张丽泰", "V0"),
    ("张三-李四-V0.pdf",                    "张三",               "李四",   "V0"),
    ("王五-赵六-入组.pdf",                   "王五",               "赵六",   "V0"),
    ("李医生-患者一-V2.pdf",                 "李医生",             "患者一", "V2"),
]

all_pass = True
for fname, exp_doc, exp_pat, exp_vt in cases:
    r = parse_voucher_filename(fname)
    ok = (r["doctor"] == exp_doc and
          r["patient"] == exp_pat and
          r["visit_type"] == exp_vt)
    status = "PASS" if ok else "FAIL"
    if not ok:
        all_pass = False
    print(f"[{status}] {fname}")
    if not ok:
        print(f"       expected: doctor={exp_doc!r}, patient={exp_pat!r}, visit_type={exp_vt!r}")
        print(f"       got:      doctor={r['doctor']!r}, patient={r['patient']!r}, visit_type={r['visit_type']!r}")

print()
print("全部通过！" if all_pass else "有用例失败，请检查")
