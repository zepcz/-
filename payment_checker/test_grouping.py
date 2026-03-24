# -*- coding: utf-8 -*-
"""
验证少数民族医生姓名的提取和分组逻辑
"""
from payment_checker import extract_name_prefix, parse_voucher_filename, _normalize_doctor_name

print("=" * 60)
print("1. extract_name_prefix 测试（医生材料文件名）")
print("=" * 60)

cases_prefix = [
    # (文件名, 期望结果)
    ("叶力夏提-阿德力别克-执业证.jpg",   "叶力夏提-阿德力别克"),
    ("叶力夏提·阿德力别克-执业证.jpg",   "叶力夏提·阿德力别克"),
    ("叶力夏提-阿德力别克-胸牌.jpg",    "叶力夏提-阿德力别克"),
    ("叶力夏提-阿德力别克-协作协议.pdf", "叶力夏提-阿德力别克"),
    ("叶力夏提-阿德力别克-操作手册.pdf", "叶力夏提-阿德力别克"),
    ("张三-执业证.pdf",                  "张三"),
    ("王五-胸牌.jpg",                    "王五"),
    ("张丽泰-知情同意书.pdf",            "张丽泰"),
]

all_pass = True
for fname, expected in cases_prefix:
    got = extract_name_prefix(fname)
    ok = got == expected
    if not ok:
        all_pass = False
    print(f"  [{'PASS' if ok else 'FAIL'}] {fname}")
    if not ok:
        print(f"        期望: {expected!r}")
        print(f"        实得: {got!r}")

print()
print("=" * 60)
print("2. parse_voucher_filename 测试（终审凭证文件名）")
print("=" * 60)

cases_voucher = [
    ("叶力夏提-阿德力别克-张丽泰-v0.pdf",  "叶力夏提-阿德力别克", "张丽泰", "V0"),
    ("叶力夏提-阿德力别克-张丽泰-V1.pdf",  "叶力夏提-阿德力别克", "张丽泰", "V1"),
    ("叶力夏提·阿德力别克-张丽泰-v0.pdf", "叶力夏提·阿德力别克","张丽泰", "V0"),
    ("张三-李四-V0.pdf",                   "张三",               "李四",   "V0"),
    ("王五-赵六-入组.pdf",                  "王五",               "赵六",   "V0"),
]

for fname, exp_doc, exp_pat, exp_vt in cases_voucher:
    r = parse_voucher_filename(fname)
    ok = r["doctor"]==exp_doc and r["patient"]==exp_pat and r["visit_type"]==exp_vt
    if not ok:
        all_pass = False
    print(f"  [{'PASS' if ok else 'FAIL'}] {fname}")
    if not ok:
        print(f"        期望: doctor={exp_doc!r}, patient={exp_pat!r}, visit_type={exp_vt!r}")
        print(f"        实得: doctor={r['doctor']!r}, patient={r['patient']!r}, visit_type={r['visit_type']!r}")

print()
print("=" * 60)
print("3. 名字标准化对比测试（合并逻辑）")
print("=" * 60)

norm_cases = [
    ("叶力夏提-阿德力别克", "叶力夏提-阿德力别克", True),
    ("叶力夏提·阿德力别克", "叶力夏提-阿德力别克", True),
    ("叶力夏提",            "叶力夏提-阿德力别克", False),  # short 是 long 的前缀
]
for a, b, expect_eq in norm_cases:
    na, nb = _normalize_doctor_name(a), _normalize_doctor_name(b)
    is_eq = na == nb
    is_prefix = nb.startswith(na + "-") and len(na) < len(nb)
    result = is_eq or is_prefix
    ok = result == expect_eq
    if not ok:
        all_pass = False
    status = "PASS" if ok else "FAIL"
    desc = "相等" if is_eq else ("前缀" if is_prefix else "无关")
    print(f"  [{status}] {a!r} vs {b!r} → {desc}")

print()
print("全部通过！" if all_pass else "有用例失败，请检查上方输出")
