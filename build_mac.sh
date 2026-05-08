#!/bin/bash
# Mac 版打包脚本 — 生成 .app 双击即用
# 使用方法: 在 Mac 上打开终端，cd 到此目录，运行 ./build_mac.sh

set -e
cd "$(dirname "$0")"

echo "============================================"
echo "  AI 用户需求发现系统 — Mac 打包工具"
echo "============================================"

# 1. 安装 Python（如果没有）
if ! command -v python3 &> /dev/null; then
    echo "[错误] 需要先安装 Python 3"
    echo "安装方式: brew install python3"
    echo "或在浏览器打开: https://www.python.org/downloads/"
    exit 1
fi
echo "[OK] Python3: $(python3 --version)"

# 2. 安装依赖
echo "[安装] pip 依赖..."
pip3 install pyinstaller flask httpx openpyxl -q 2>/dev/null || \
pip3 install pyinstaller flask httpx openpyxl --quiet
echo "[OK] 依赖就绪"

# 3. 清理旧文件
rm -rf build_temp dist "AI需求分析.spec"

# 4. PyInstaller 打包（Mac 上用冒号分隔 add-data）
echo "[打包] 正在生成 Mac 应用..."
pyinstaller \
    --onefile \
    --add-data "templates/index.html:templates" \
    --name "AI需求分析" \
    --distpath "./dist" \
    --workpath "./build_temp" \
    app.py

echo ""
echo "============================================"
echo "  打包完成!"
echo "  文件位置: dist/AI需求分析"
echo "  双击即可运行，首次运行可能需要在「系统设置 > 隐私与安全性」中允许"
echo "============================================"

# 5. 打开 dist 文件夹
open dist
