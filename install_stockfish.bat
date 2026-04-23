@echo off
chcp 65001 >nul
echo =============================================
echo  西洋棋分析助手 - 安裝程式
echo =============================================
echo.

echo [1/2] 安裝 Python 套件...
pip install chess --quiet
if %errorlevel% neq 0 (
    echo 錯誤：pip 安裝失敗，請確認已安裝 Python
    pause
    exit /b 1
)
echo      ✓ chess 套件安裝完成

echo.
echo [2/2] 下載 Stockfish 引擎...
python download_stockfish.py
if %errorlevel% neq 0 (
    echo.
    echo 自動下載失敗，請手動安裝：
    echo 1. 前往 https://stockfishchess.org/download/
    echo 2. 下載 Windows 版本
    echo 3. 解壓縮後將 stockfish.exe 放在本程式目錄
    echo.
) else (
    echo      ✓ Stockfish 引擎安裝完成
)

echo.
echo =============================================
echo  安裝完成！執行 run_chess.bat 啟動程式
echo =============================================
pause
