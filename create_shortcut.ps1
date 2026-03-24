$ws = New-Object -ComObject WScript.Shell
$desktop = [Environment]::GetFolderPath('Desktop')
$sc = $ws.CreateShortcut("$desktop\支付材料审核系统.lnk")
$sc.TargetPath = "C:\Users\18397\AppData\Local\Programs\Python\Python311\pythonw.exe"
$sc.Arguments = "D:\支付优化\payment_checker\launcher.pyw"
$sc.WorkingDirectory = "D:\支付优化\payment_checker"
$sc.Description = "支付材料审核系统"
$sc.IconLocation = "C:\Users\18397\AppData\Local\Programs\Python\Python311\pythonw.exe,0"
$sc.Save()
Write-Host "快捷方式已创建: $desktop\支付材料审核系统.lnk"
