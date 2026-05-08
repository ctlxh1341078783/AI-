@echo off
chcp 65001 >nul
cd /d "%~dp0"
title 打包 AI需求分析.exe

echo ============================================
echo   AI 用户需求发现系统 — Windows 打包工具
echo ============================================

:: 检查 Python
where python >nul 2>&1
if %errorlevel% neq 0 (
    echo [错误] 找不到 python
    pause
    exit /b 1
)

:: 安装依赖
echo [安装] pip 依赖...
pip install pyinstaller flask httpx openpyxl -i https://pypi.tuna.tsinghua.edu.cn/simple -q
echo [OK] 依赖就绪

:: 清理旧文件
if exist "build_temp" rmdir /s /q "build_temp"
if exist "dist" rmdir /s /q "dist"
if exist "AI需求分析.spec" del /q "AI需求分析.spec"

:: 打包
echo [打包] 正在生成 exe...
pyinstaller --onefile --add-data "templates/index.html;templates" --name "AI需求分析" --distpath "./dist" --workpath "./build_temp" app.py

echo.
echo ============================================
echo   打包完成! 文件在 dist\AI需求分析.exe
echo   双击即可运行
echo ============================================
pause
