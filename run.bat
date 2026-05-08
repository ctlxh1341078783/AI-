@echo off
chcp 65001 >nul
title AI 用户需求发现系统
cd /d "%~dp0"

echo ============================================
echo   AI 用户需求发现系统
echo ============================================

:: 检查 Python
where python >nul 2>&1
if %errorlevel% neq 0 (
    echo [错误] 找不到 python，请先安装 Python 3.8+
    echo 下载地址: https://www.python.org/downloads/
    pause
    exit /b 1
)
echo [OK] Python 已找到:
python --version
echo.

:: 安装依赖 (静默，已安装则跳过)
echo [检查] 安装依赖...
pip install flask httpx openpyxl -i https://pypi.tuna.tsinghua.edu.cn/simple -q 2>&1
echo [OK] 依赖就绪
echo.

echo ============================================
echo   启动服务: http://127.0.0.1:5001
echo   关闭本窗口即停止服务
echo ============================================

:: 启动
python app.py
pause
