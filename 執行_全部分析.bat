@echo off
chcp 65001 >nul
echo ============================================
echo  全部海关资料 一键分析工具
echo ============================================
echo.
echo 正在扫描所有资料夹并分析，请稍候...
echo (档案较多，约需 1-3 分钟)
echo.
python "C:\Users\kun83\Desktop\EXCEL分析\全部分析.py"
echo.
echo 完成！输出档案在：C:\Users\kun83\Desktop\EXCEL分析\
echo.
echo 按任意键关闭...
pause >nul
