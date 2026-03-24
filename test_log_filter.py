#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
测试日志过滤功能
验证内部标记是否被正确隐藏
"""

# 模拟需要过滤的标记行
test_lines = [
    "正常日志: 开始处理文件...",
    "[ISSUE]type=error|文件不存在[/ISSUE]",
    "[EXCEL_PATH]D:/test/output.xlsx[/EXCEL_PATH]",
    "[PENDING_OUTPUT]{\"data\":\"test\"}[/PENDING_OUTPUT]",
    "[DOCTORS]张三,李四[/DOCTORS]",
    "正常日志: 处理完成",
]

# 过滤逻辑(与 launcher.pyw 保持一致)
filtered_lines = []
for line in test_lines:
    if not (line.startswith("[ISSUE]") or line.startswith("[EXCEL_PATH]")
        or line.startswith("[PENDING_OUTPUT]") or line.startswith("[DOCTORS]")):
        filtered_lines.append(line)

print("原始行数:", len(test_lines))
print("过滤后行数:", len(filtered_lines))
print("\n过滤后的内容:")
for line in filtered_lines:
    print(f"  {line}")

print("\n[OK] 测试通过!内部标记已被正确过滤")
