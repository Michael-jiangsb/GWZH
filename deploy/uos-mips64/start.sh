#!/bin/bash
# ============================================================
#  机关公文排版工具 — 启动脚本
# ============================================================

SCRIPT_DIR="$(cd "$(dirname "$0")" && pwd)"
cd "$SCRIPT_DIR"

# 查找 Python 3
PYTHON3=""
for py in python3.11 python3.9 python3.7 python3; do
    if command -v "$py" &>/dev/null; then
        PYTHON3="$py"
        break
    fi
done

if [ -z "$PYTHON3" ]; then
    echo "[!] 未找到 Python 3，请先运行 install.sh 安装依赖"
    read -p "按回车键退出..."
    exit 1
fi

echo "正在启动机关公文排版工具..."
echo ""

# 启动 Flask 应用
$PYTHON3 app.py

# 如果 Flask 异常退出，暂停以便查看错误信息
if [ $? -ne 0 ]; then
    echo ""
    echo "[!] 程序异常退出，请检查上方错误信息"
    read -p "按回车键关闭..."
fi
