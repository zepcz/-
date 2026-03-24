import py_compile, sys

files = [
    r'D:\支付优化\payment_checker\payment_checker.py',
    r'D:\支付优化\payment_checker\report_docx.py',
    r'D:\支付优化\payment_checker\signature_checker.py',
    r'D:\支付优化\payment_checker\archive_manager.py',
]
ok = True
for f in files:
    try:
        py_compile.compile(f, doraise=True)
        print(f'OK: {f}')
    except py_compile.PyCompileError as e:
        print(f'ERROR: {f}\n  {e}')
        ok = False
sys.exit(0 if ok else 1)
