#!/bin/bash
# AI 用户需求发现系统 — Mac/Linux 启动脚本
set -e

cd "$(dirname "$0")"

echo "============================================"
echo "  AI 用户需求发现系统"
echo "============================================"

# 检查 Python
if ! command -v python3 &> /dev/null; then
    echo "[错误] 找不到 python3，请先安装 Python 3.8+"
    echo "Mac 安装: brew install python3"
    echo "或访问: https://www.python.org/downloads/"
    exit 1
fi
echo "[OK] Python 已找到:"
python3 --version
echo

# 安装依赖
echo "[检查] 安装依赖..."
pip3 install flask httpx openpyxl -i https://pypi.tuna.tsinghua.edu.cn/simple -q 2>/dev/null || \
pip3 install flask httpx openpyxl -q
echo "[OK] 依赖就绪"
echo

echo "============================================"
echo "  启动服务: http://127.0.0.1:5001"
echo "  按 Ctrl+C 停止服务"
echo "============================================"

python3 app.py
