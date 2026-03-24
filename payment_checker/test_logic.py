import sys
sys.path.insert(0, r'D:\支付优化\payment_checker')
from pdf_parser import extract_text, has_signature_image, extract_patient_visit_info
from signature_checker import verify_signature_in_pdf
from history_manager import save_record, load_latest_record, compare_records
from payment_calculator import calculate_payment, generate_excel, check_visit_interval
print("所有模块导入 OK")

# 快速测试费用计算
records = [
    {"patient_name": "李四", "visit_type": "V0", "visit_date": "2026-01-15", "doctor_name": "张三"},
    {"patient_name": "王五", "visit_type": "V1", "visit_date": "2026-04-20", "doctor_name": "张三"},
    {"patient_name": "赵六", "visit_type": "V1", "visit_date": "2026-02-01", "doctor_name": "张三"},  # 间隔太短
]
history = [
    {"patient_name": "王五", "visit_type": "V0", "visit_date": "2026-01-10"},
    {"patient_name": "赵六", "visit_type": "V0", "visit_date": "2026-01-25"},  # 赵六上次在1月，现在2月，不足3个月
]
result = calculate_payment(records, history)
for r in result:
    print(f"  {r['patient_name']} {r['visit_type']}: 医生={r['doctor_fee']}元 患者={r['patient_fee']}元 合规={r['interval_ok']} {r['warning']}")

# 测试Excel生成
import os
out = r'D:\支付优化\test_output.xlsx'
generate_excel("张三", result, out, ["测试问题1", "测试问题2"])
print(f"Excel生成: {out} -> {os.path.exists(out)}")
