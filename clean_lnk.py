import os
desktop = r'C:\Users\18397\Desktop'
keep = ['Docker Desktop', 'WorkBuddy', 'WPS Office', '剪映专业版', '飞书']
for f in os.listdir(desktop):
    if f.endswith('.lnk') and not any(k in f for k in keep):
        try:
            os.remove(os.path.join(desktop, f))
            print(f"已删除: {f}")
        except Exception as e:
            print(f"删除失败 {f}: {e}")
print("完成")
