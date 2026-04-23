@echo off
chcp 65001 >nul
echo ====================================
echo  单一海关资料分析工具
echo ====================================
echo.
echo 请将要分析的 .xls 档案拖曳到这里，然后按 Enter
echo (或直接按 Enter 使用预设档案 Tapioca-2026-20FEB-MAR.xls)
echo.
set /p FILEPATH=档案路径:

if "%FILEPATH%"=="" (
    python "C:\Users\kun83\Desktop\EXCEL分析\tapioca_analysis.py"
) else (
    python "C:\Users\kun83\Desktop\EXCEL分析\tapioca_analysis.py" %FILEPATH%
)

echo.
echo 分析完成！按任意键关闭...
pause >nul
