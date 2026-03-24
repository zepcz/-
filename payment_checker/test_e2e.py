# -*- coding: utf-8 -*-
"""
端到端测试：模拟少数民族医生叶力夏提-阿德力别克的全流程姓名识别
"""
from payment_checker import (
    _extract_chinese_only,
    _strip_category_keywords,
    extract_name_prefix,
    parse_voucher_filename,
)
from pdf_parser import parse_filename_info

ok = True

def check(label, got, expect):
    global ok
    if got == expect:
        print(f"  [PASS] {label}: 「{got}」")
    else:
        print(f"  [FAIL] {label}")
        print(f"         期望: 「{expect}」")
        print(f"         实际: 「{got}」")
        ok = False

# ── 1. 执业证文件名 → 医生名 ──────────────────────────────
print("\n=== 1. 执业证/胸牌 → 医生名 ===")
check("少数民族执业证", extract_name_prefix("叶力夏提-阿德力别克-执业证.jpg"), "叶力夏提阿德力别克")
check("少数民族胸牌",   extract_name_prefix("叶力夏提-阿德力别克-胸牌.png"), "叶力夏提阿德力别克")
check("普通执业证",     extract_name_prefix("张三-执业证.pdf"),              "张三")
check("带点号执业证",   extract_name_prefix("叶力夏提·阿德力别克-执业证.jpg"), "叶力夏提阿德力别克")

# ── 2. 知情同意书文件名 → 患者名 ─────────────────────────
print("\n=== 2. 知情同意书 → 患者名 ===")
check("普通患者",       _strip_category_keywords("张丽泰-知情同意书"),   "张丽泰")
check("少数民族患者",   _strip_category_keywords("阿米尔-知情同意书"),   "阿米尔")
check("知情同意(无书)", _strip_category_keywords("张丽泰-知情同意"),     "张丽泰")

# ── 3. 终审凭证文件名 + 已知患者 → 医生名 + 患者名 ────────
print("\n=== 3. 终审凭证（已知患者集合）→ 医生名 + 患者名 ===")
known = {"张丽泰"}

r = parse_voucher_filename("叶力夏提-阿德力别克-张丽泰-v0.pdf", known_patients=known)
check("少数民族医生-V0-医生名", r["doctor"],     "叶力夏提阿德力别克")
check("少数民族医生-V0-患者名", r["patient"],    "张丽泰")
check("少数民族医生-V0-访视",   r["visit_type"], "V0")

r2 = parse_voucher_filename("叶力夏提-阿德力别克-张丽泰-v1.pdf", known_patients=known)
check("少数民族医生-V1-医生名", r2["doctor"],     "叶力夏提阿德力别克")
check("少数民族医生-V1-患者名", r2["patient"],    "张丽泰")
check("少数民族医生-V1-访视",   r2["visit_type"], "V1")

r3 = parse_voucher_filename("张三-李四-v0.pdf", known_patients={"李四"})
check("普通医生-V0-医生名", r3["doctor"],     "张三")
check("普通医生-V0-患者名", r3["patient"],    "李四")
check("普通医生-V0-访视",   r3["visit_type"], "V0")

# ── 4. 终审凭证文件名（兜底，无已知患者）────────────────────
print("\n=== 4. 终审凭证（兜底，无已知患者）===")
r4 = parse_voucher_filename("叶力夏提-阿德力别克-张丽泰-v0.pdf")
check("兜底-医生名", r4["doctor"],     "叶力夏提阿德力别克")
check("兜底-患者名", r4["patient"],    "张丽泰")
check("兜底-访视",   r4["visit_type"], "V0")

# ── 5. pdf_parser.parse_filename_info 与 payment_checker 一致 ──
print("\n=== 5. pdf_parser.parse_filename_info ===")
fi = parse_filename_info("叶力夏提-阿德力别克-张丽泰-v0.pdf", known_patients={"张丽泰"})
check("pdf_parser-医生名", fi["doctor_name"],  "叶力夏提阿德力别克")
check("pdf_parser-患者名", fi["patient_name"], "张丽泰")
check("pdf_parser-访视",   fi["visit_type"],   "V0")

fi2 = parse_filename_info("叶力夏提-阿德力别克-张丽泰-v0.pdf")  # 无已知患者
check("pdf_parser-兜底-医生", fi2["doctor_name"],  "叶力夏提阿德力别克")
check("pdf_parser-兜底-患者", fi2["patient_name"], "张丽泰")

print()
print("=" * 40)
print("全部通过！" if ok else "有用例失败，请检查！")
print("=" * 40)
