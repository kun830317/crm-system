@echo off
chcp 65001 >nul
title 西洋棋學習分析助手
python chess_analyzer.py
if %errorlevel% neq 0 (
    echo.
    echo 啟動失敗。正在嘗試安裝依賴套件...
    pip install chess
    python chess_analyzer.py
)
