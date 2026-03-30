#!/bin/bash
# ═══════════════════════════════════════════════════════════
#  大商所持仓排名日报 Skill — 一键远程安装
#
#  安装方式（任选一种）:
#
#  方式1 - curl:
#    bash <(curl -sL https://raw.githubusercontent.com/openzz-ai/dce-position-report/main/install.sh)
#
#  方式2 - git clone:
#    git clone https://github.com/openzz-ai/dce-position-report.git /tmp/dce-skill && bash /tmp/dce-skill/install.sh
#
# ═══════════════════════════════════════════════════════════
set -e

SKILL_NAME="dce-position-report"
SKILL_DIR="$HOME/.claude/skills/$SKILL_NAME"
REPO_RAW="https://raw.githubusercontent.com/openzz-ai/dce-position-report/main"

echo ""
echo "╔════════════════════════════════════════════════╗"
echo "║   大商所持仓排名日报 Skill · 安装器           ║"
echo "╚════════════════════════════════════════════════╝"
echo ""

# ── 1. 创建目录 ──
echo "📁 创建 Skill 目录: $SKILL_DIR"
mkdir -p "$SKILL_DIR/scripts"

# ── 2. 下载/复制文件 ──
# 判断是本地安装还是远程安装
SELF_DIR="$(cd "$(dirname "$0")" 2>/dev/null && pwd)"

if [ -f "$SELF_DIR/SKILL.md" ] && [ -f "$SELF_DIR/scripts/dce_fetcher.py" ]; then
    # 本地模式：从 clone 下来的仓库复制
    echo "📄 本地安装模式..."
    cp "$SELF_DIR/SKILL.md"               "$SKILL_DIR/SKILL.md"
    cp "$SELF_DIR/scripts/dce_fetcher.py"  "$SKILL_DIR/scripts/dce_fetcher.py"
else
    # 远程模式：直接下载
    echo "📥 远程安装模式..."
    curl -sL "$REPO_RAW/SKILL.md"               -o "$SKILL_DIR/SKILL.md"
    curl -sL "$REPO_RAW/scripts/dce_fetcher.py"  -o "$SKILL_DIR/scripts/dce_fetcher.py"
fi

chmod +x "$SKILL_DIR/scripts/dce_fetcher.py"

# ── 3. 安装 Python 依赖 ──
echo "🐍 安装 Python 依赖..."
pip3 install requests pandas openpyxl lxml -q 2>/dev/null \
  || pip3 install requests pandas openpyxl lxml --break-system-packages -q 2>/dev/null \
  || echo "⚠️  自动安装失败，请手动: pip3 install requests pandas openpyxl lxml"

# ── 4. 验证 ──
echo "🔍 验证..."
python3 -c "import requests,pandas,openpyxl,lxml; print('  ✅ Python 依赖 OK')" 2>/dev/null \
  || echo "  ⚠️ 部分依赖缺失，请检查"

[ -f "$SKILL_DIR/SKILL.md" ]               && echo "  ✅ SKILL.md" || echo "  ❌ SKILL.md 缺失"
[ -f "$SKILL_DIR/scripts/dce_fetcher.py" ]  && echo "  ✅ dce_fetcher.py" || echo "  ❌ dce_fetcher.py 缺失"

echo ""
echo "════════════════════════════════════════════════"
echo "✅ 安装完成!"
echo ""
echo "📂 路径: $SKILL_DIR/"
echo ""
echo "🚀 使用: 对 Claude Code 说——"
echo "   \"跑一下今天的持仓报告\""
echo "   \"帮我看下3月28号的玉米持仓排名\""
echo "   \"c2605 持仓数据，日期20260328\""
echo "════════════════════════════════════════════════"
