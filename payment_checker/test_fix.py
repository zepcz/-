# -*- coding: utf-8 -*-
from payment_checker import (
    _extract_chinese_only, _strip_category_keywords,
    extract_name_prefix, parse_voucher_filename
)

ok = True

def check(label, got, expect):
    global ok
    if got == expect:
        print(f"  [PASS] {label}: {got}")
    else:
        print(f"  [FAIL] {label}")
        print(f"         期望: {expect}")
        print(f"         实际: {got}")
        ok = False

print("=== 基础函数 ===")
check("纯汉字提取", _extract_chinese_only("叶力夏提-阿德力别克-执业证"), "叶力夏提阿德力别克执业证")
check("去关键词-执业证", _strip_category_keywords("叶力夏提-阿德力别克-执业证"), "叶力夏提阿德力别克")
check("去关键词-知情同意书", _strip_category_keywords("张丽泰-知情同意书"), "张丽泰")
check("去关键词-胸牌", _strip_category_keywords("张三-胸牌"), "张三")

print("\n=== extract_name_prefix ===")
check("少数民族执业证", extract_name_prefix("叶力夏提-阿德力别克-执业证.jpg"), "叶力夏提阿德力别克")
check("普通知情同意书", extract_name_prefix("张丽泰-知情同意书.pdf"), "张丽泰")
check("普通执业证", extract_name_prefix("张三-执业证.pdf"), "张三")

print("\n=== parse_voucher_filename（已知患者）===")
r = parse_voucher_filename("叶力夏提-阿德力别克-张丽泰-v0.pdf", known_patients={"张丽泰"})
check("少数民族医生-患者", r["doctor"], "叶力夏提阿德力别克")
check("少数民族-患者名", r["patient"], "张丽泰")
check("少数民族-访视", r["visit_type"], "V0")

r2 = parse_voucher_filename("张三-李四-v1.pdf", known_patients={"李四"})
check("普通-医生", r2["doctor"], "张三")
check("普通-患者", r2["patient"], "李四")
check("普通-访视", r2["visit_type"], "V1")

print("\n=== parse_voucher_filename（兜底，无已知患者）===")
r3 = parse_voucher_filename("叶力夏提-阿德力别克-张丽泰-v0.pdf")
check("兜底-医生", r3["doctor"], "叶力夏提阿德力别克")
check("兜底-患者", r3["patient"], "张丽泰")
check("兜底-访视", r3["visit_type"], "V0")

print()
print("全部通过！" if ok else "有用例失败，请检查")
