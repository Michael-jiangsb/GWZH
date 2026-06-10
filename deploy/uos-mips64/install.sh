#!/bin/bash
# ============================================================
#  机关公文排版工具 — 统信UOS/龙芯MIPS64 安装脚本
#  适用于：统信UOS专业版(1050)、龙芯3A4000 MIPS64
# ============================================================

set -e

SCRIPT_DIR="$(cd "$(dirname "$0")" && pwd)"
APP_NAME="gw-formatter"
DESKTOP_FILE="$HOME/.local/share/applications/${APP_NAME}.desktop"

echo "============================================"
echo "  机关公文排版工具 — 安装程序"
echo "  目标平台：统信UOS / 龙芯MIPS64"
echo "============================================"
echo ""

# --------------------------------------------------
# 1. 检查 Python 3
# --------------------------------------------------
echo "[1/5] 检查 Python 3 环境..."
PYTHON3=""

# UOS 1050 可能自带 python3.7，也可能在 /opt 下有更高版本
for py in python3.11 python3.9 python3.7 python3; do
    if command -v "$py" &>/dev/null; then
        PYTHON3="$py"
        break
    fi
done

if [ -z "$PYTHON3" ]; then
    echo "[!] 未找到 Python 3，请先安装："
    echo "    sudo apt install python3 python3-pip python3-dev"
    exit 1
fi

PY_VER=$($PYTHON3 --version 2>&1)
echo "    找到: $PY_VER ($(which $PYTHON3))"

# --------------------------------------------------
# 2. 检查/安装 pip
# --------------------------------------------------
echo "[2/5] 检查 pip..."
if ! $PYTHON3 -m pip --version &>/dev/null; then
    echo "    pip 未安装，正在安装..."
    sudo apt update
    sudo apt install -y python3-pip
fi
echo "    pip 已就绪"

# --------------------------------------------------
# 3. 安装系统级依赖（C 扩展的底层库）
# --------------------------------------------------
echo "[3/5] 安装系统依赖（lxml, python3-dev 等）..."
# lxml 有 C 扩展，在 MIPS64 上需要编译或使用系统预编译包
sudo apt update
sudo apt install -y \
    python3-dev \
    python3-lxml \
    python3-markupsafe \
    gcc \
    libxml2-dev \
    libxslt1-dev \
    2>/dev/null || echo "    [!] 部分系统包安装失败，将尝试 pip 安装"

# --------------------------------------------------
# 4. 安装 Python 依赖
# --------------------------------------------------
echo "[4/5] 安装 Python 依赖..."
cd "$SCRIPT_DIR"

# 先尝试用 apt 的包，如果系统没有则 pip 安装
$PYTHON3 -m pip install --user --upgrade pip 2>/dev/null || true

# 安装纯 Python 包
echo "    安装 Flask 和 python-docx..."
$PYTHON3 -m pip install --user \
    flask \
    python-docx \
    werkzeug \
    2>&1 | tail -3

# 验证关键依赖
echo "    验证依赖..."
$PYTHON3 -c "import flask; print('    flask', flask.__version__)" || {
    echo "[!] Flask 安装失败！"
    exit 1
}
$PYTHON3 -c "import docx; print('    python-docx 已安装')" || {
    echo "[!] python-docx 安装失败！"
    exit 1
}

# --------------------------------------------------
# 5. 创建桌面快捷方式
# --------------------------------------------------
echo "[5/5] 创建桌面快捷方式..."

mkdir -p "$HOME/.local/share/applications"

cat > "$DESKTOP_FILE" << 'DESKTOPEOF'
[Desktop Entry]
Name=机关公文排版工具
Name[zh_CN]=机关公文排版工具
Comment=公文格式自动排版
Comment[zh_CN]=根据公文格式规范自动排版Word文档
Exec=bash SCRIPT_DIR/start.sh
Path=SCRIPT_DIR
Icon=applications-office
Terminal=true
Type=Application
Categories=Office;WordProcessor;
StartupNotify=true
DESKTOPEOF

# 替换占位符为实际路径
sed -i "s|SCRIPT_DIR|$SCRIPT_DIR|g" "$DESKTOP_FILE"

echo ""
echo "============================================"
echo "  安装完成！"
echo "============================================"
echo ""
echo "  使用方法："
echo "    1. 终端启动:  bash $SCRIPT_DIR/start.sh"
echo "    2. 桌面启动:  在开始菜单中找到「机关公文排版工具」"
echo "    3. 浏览器访问: http://localhost:5000"
echo ""
echo "  如果桌面快捷方式未出现，请注销后重新登录。"
echo "============================================"
