@echo off
chcp 65001 >nul
echo ========================================
echo      MineRU结果转换器
echo ========================================
echo.

REM 启动图形界面
python gui.py

if errorlevel 1 (
    echo.
    echo 错误：启动失败！
    echo 请确保已安装所有依赖：
    echo   pip install -r requirements.txt
    echo.
    pause
)
