import ast, sys
files = [
    "payment_checker.py",
    "signature_checker.py",
    "payment_calculator.py",
    "pdf_parser.py",
]
ok = True
for fn in files:
    try:
        with open(fn, encoding="utf-8") as f:
            ast.parse(f.read())
        print(f"[OK] {fn}")
    except SyntaxError as e:
        print(f"[FAIL] {fn}: {e}")
        ok = False

print()
# 检查新依赖 Pillow
try:
    from PIL import Image
    print("[OK] Pillow 已安装")
except ImportError:
    print("[缺失] Pillow 未安装，运行: pip install Pillow")
    ok = False

try:
    from openpyxl.drawing.image import Image as XLImage
    print("[OK] openpyxl Image 可用")
except ImportError as e:
    print(f"[FAIL] openpyxl Image: {e}")
    ok = False

print()
print("全部检查通过！" if ok else "存在问题，请查看上方输出")
