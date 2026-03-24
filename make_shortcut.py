import os
import sys

# 先删掉乱码的那个
desktop = os.path.join(os.environ['USERPROFILE'], 'Desktop')
for f in os.listdir(desktop):
    if f.endswith('.lnk') and '支付' in f:
        os.remove(os.path.join(desktop, f))
        print(f"已删除旧快捷方式: {f}")

# 用 win32com 或 os.system 创建
try:
    import win32com.client
    ws = win32com.client.Dispatch("WScript.Shell")
    shortcut_path = os.path.join(desktop, "支付材料审核系统.lnk")
    sc = ws.CreateShortcut(shortcut_path)
    sc.TargetPath = r"C:\Users\18397\AppData\Local\Programs\Python\Python311\pythonw.exe"
    sc.Arguments = r"D:\支付优化\payment_checker\launcher.pyw"
    sc.WorkingDirectory = r"D:\支付优化\payment_checker"
    sc.Description = "支付材料审核系统"
    sc.IconLocation = r"C:\Users\18397\AppData\Local\Programs\Python\Python311\pythonw.exe,0"
    sc.Save()
    print(f"快捷方式已创建: {shortcut_path}")
except ImportError:
    # 没有 win32com，用 .url 文件作为替代（不能传参数，改用 .bat）
    bat_path = os.path.join(desktop, "支付材料审核系统.bat")
    with open(bat_path, 'w', encoding='gbk') as f:
        f.write('@echo off\n')
        f.write('start "" "C:\\Users\\18397\\AppData\\Local\\Programs\\Python\\Python311\\pythonw.exe" "D:\\支付优化\\payment_checker\\launcher.pyw"\n')
    print(f"已在桌面创建批处理启动文件: {bat_path}")
