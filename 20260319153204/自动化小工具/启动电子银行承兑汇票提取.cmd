@echo off
chcp 65001 >nul
setlocal
cd /d "%~dp0"
"D:\18.AI\CodeBuddy\.conda-py310\python.exe" "D:\18.AI\CodeBuddy\自动化小工具\电子银行承兑汇票提取.py"
echo.
echo 程序已结束，按任意键关闭窗口...
pause >nul
