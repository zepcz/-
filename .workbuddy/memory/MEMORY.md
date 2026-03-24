# 支付优化项目 长期记忆

## 项目性质
临床试验支付材料自动化审核系统（v3.0），位于 `d:/支付优化/`。

## 核心功能
- AI 识别执业证/胸牌（通义千问 VL，API Key 在 signature_checker.py 第15行）
- 协议/手册/知情同意书签字检测
- 终审凭证访视信息提取 + 费用计算（V0=500元，V1-V8=200元，患者=70元，间隔>3个月）
- 生成支付明细 Excel + 留痕凭证 Word + 审核报告 Word

## 重要修复记录（2026-03-17）
图片留痕问题根因：临时图片目录在审核结束时被清理，Word生成时图片已消失。
修复方案：审核结束前将图片迁移到 `output_dir/images/`，并用 `_remap_result_paths()` 同步更新路径；加了 `_depth>20` 防止 all_pages 循环引用导致栈溢出。

## 打包发布（2026-03-24）
- PyInstaller 打包配置：`payment_checker/打包配置.spec`
- 打包输出：`payment_checker/dist/支付材料审核系统.exe`（148MB，Windows 独立运行）
- 发布方式：Cloudflare R2 对象存储，开启 Public Access 后生成下载链接

## 文件结构关键路径
- 启动器：`payment_checker/launcher.pyw`（tkinter GUI）
- 主流程：`payment_checker/payment_checker.py`
- 历史记录：`payment_checker/history/<医生名>/时间戳.json`
- 输出目录：`d:/支付优化/YYYYMMDD/`（按日期自动创建）
- 项目介绍：`d:/支付优化/项目介绍.md`
