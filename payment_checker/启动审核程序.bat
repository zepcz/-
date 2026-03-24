@echo off
chcp 65001 >nul
title 支付材料审核系统

:: 检查Python是否安装
python --version >nul 2>&1
if %errorlevel% neq 0 (
    echo [错误] 未检测到Python，请先安装Python 3.8及以上版本
    echo 下载地址: https://www.python.org/downloads/
    pause
    exit /b
)

:: 自动安装依赖
echo 正在检查依赖...
python -c "import tkinter" >nul 2>&1
if %errorlevel% neq 0 (
    echo [提示] tkinter未找到，请重新安装Python并勾选tcl/tk选项
    pause
    exit /b
)

:: 启动图形界面
echo 正在启动支付材料审核系统...
start "" pythonw "%~dp0launcher.pyw"
exit
