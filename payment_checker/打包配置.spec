# -*- mode: python ; coding: utf-8 -*-
# PyInstaller 打包配置
# 用法：在 payment_checker/ 目录下执行
#   pyinstaller 打包配置.spec

from PyInstaller.utils.hooks import collect_data_files, collect_submodules

block_cipher = None

a = Analysis(
    ['launcher.pyw'],
    pathex=['.'],
    binaries=[],
    datas=[
        # 把所有 py 模块打进去
    ],
    hiddenimports=[
        'pymupdf',
        'fitz',
        'openpyxl',
        'openpyxl.styles',
        'openpyxl.drawing.image',
        'dateutil',
        'dateutil.relativedelta',
        'PIL',
        'PIL.Image',
        'rarfile',
        'docx',
        'docx.shared',
        'docx.enum.text',
        'docx.enum.table',
        'docx.oxml',
        'requests',
        'tkinter',
        'tkinter.ttk',
        'tkinter.filedialog',
        'tkinter.messagebox',
        'tkinter.scrolledtext',
        # 本地模块
        'payment_checker',
        'signature_checker',
        'pdf_parser',
        'payment_calculator',
        'report_docx',
        'history_manager',
        'archive_manager',
        'compare_third_party',
    ],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[],
    win_no_prefer_redirects=False,
    win_private_assemblies=False,
    cipher=block_cipher,
    noarchive=False,
)

pyz = PYZ(a.pure, a.zipped_data, cipher=block_cipher)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.zipfiles,
    a.datas,
    [],
    name='支付材料审核系统',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,        # 不显示黑色命令行窗口
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon=None,            # 如有图标文件可填路径，如 icon='logo.ico'
)
