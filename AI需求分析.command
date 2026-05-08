#!/bin/bash
# Mac 一键启动 — 双击本文件即可运行
# 首次运行会自动安装依赖，之后直接启动

cd "$(dirname "$0")"

echo "============================================"
echo "  AI 用户需求发现系统"
echo "============================================"

# 检查 Python3
if ! command -v python3 &> /dev/null; then
    echo ""
    echo "⚠️  需要安装 Python 3（首次只需一次）"
    echo "正在自动安装..."
    # 尝试用 brew 安装
    if command -v brew &> /dev/null; then
        brew install python3
    else
        echo ""
        echo "请先安装 Homebrew，然后重新双击本文件："
        echo "在终端粘贴这行命令回车："
        echo '/bin/bash -c "$(curl -fsSL https://raw.githubusercontent.com/Homebrew/install/HEAD/install.sh)"'
        echo ""
        read -p "按回车退出..."
        exit 1
    fi
fi

echo "[OK] Python: $(python3 --version)"

# 安装依赖
echo "[检查] 安装依赖..."
pip3 install flask httpx openpyxl -q 2>/dev/null
echo "[OK] 依赖就绪"
echo ""

# 启动
echo "============================================"
echo "  服务启动中，浏览器即将自动打开..."
echo "  地址: http://127.0.0.1:5001"
echo "  按 Ctrl+C 或关闭此窗口停止"
echo "============================================"

python3 app.py
