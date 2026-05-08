#!/bin/bash
# Mac 一键同步到 GitHub — 双击即可

cd "$(dirname "$0")"

echo "============================================"
echo "  同步到 GitHub — 一键上传所有修改"
echo "============================================"
echo ""

git status --short
echo ""

read -p "输入本次更新内容（直接回车则自动生成）: " MSG
if [ -z "$MSG" ]; then
    MSG="更新于 $(date '+%Y-%m-%d %H:%M')"
fi

echo ""
echo "[1/3] 添加修改的文件..."
git add -A

echo "[2/3] 保存修改: $MSG"
git commit -m "$MSG"

echo "[3/3] 推送到 GitHub..."
git push

echo ""
echo "============================================"
echo "  同步完成！"
echo "============================================"
read -p "按回车退出..."
