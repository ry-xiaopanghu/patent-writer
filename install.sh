#!/usr/bin/env bash
# patent-writer 一键安装脚本
# 用法: bash install.sh

set -e

GREEN='\033[0;32m'
YELLOW='\033[1;33m'
RED='\033[0;31m'
NC='\033[0m'

info()  { echo -e "${GREEN}✓${NC} $1"; }
warn()  { echo -e "${YELLOW}⚠${NC} $1"; }
err()   { echo -e "${RED}✗${NC} $1"; exit 1; }

# 当前脚本所在目录（即 patent-writer 仓库根）
SKILL_SRC="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"

echo ""
echo "╔═══════════════════════════════════════════════════════════╗"
echo "║   patent-writer skill — 一键安装                          ║"
echo "║   中国发明专利技术交底书自动撰写                          ║"
echo "╚═══════════════════════════════════════════════════════════╝"
echo ""
echo "源目录: $SKILL_SRC"
echo ""

# ─── 1. 环境检查 ───
echo "── 1/5 环境检查 ──"

command -v python3 >/dev/null 2>&1 || err "未找到 python3，请先安装 Python 3.8+"
PY_VER=$(python3 -c 'import sys; print(f"{sys.version_info.major}.{sys.version_info.minor}")')
info "Python: $PY_VER"

command -v pip3 >/dev/null 2>&1 || command -v pip >/dev/null 2>&1 || err "未找到 pip，请安装 pip"
info "pip: 就绪"

if [ ! -d "$HOME/.claude" ]; then
    warn "未找到 ~/.claude 目录"
    warn "请确认你已安装 Claude Code 并至少打开过一次"
    err  "Claude Code 未就绪"
fi
info "Claude Code 目录: $HOME/.claude"

mkdir -p "$HOME/.claude/skills"
info "skills 目录: $HOME/.claude/skills"

# ─── 2. 安装 Python 依赖 ───
echo ""
echo "── 2/5 安装 Python 依赖（python-docx, deepxiv-sdk）──"

python3 -m pip install --quiet --upgrade python-docx deepxiv-sdk \
    || err "依赖安装失败，请手动 'pip install python-docx deepxiv-sdk' 后重试"
info "python-docx, deepxiv-sdk 安装完成"

# ─── 3. 软链接 skill ───
echo ""
echo "── 3/5 链接 skill 到 ~/.claude/skills/patent-writer ──"

TARGET="$HOME/.claude/skills/patent-writer"

if [ -L "$TARGET" ]; then
    warn "已存在软链接，将先移除"
    rm "$TARGET"
elif [ -d "$TARGET" ]; then
    warn "已存在同名目录: $TARGET"
    read -r -p "覆盖吗？[y/N] " yn
    if [[ "$yn" =~ ^[Yy]$ ]]; then
        BACKUP="$TARGET.backup-$(date +%Y%m%d-%H%M%S)"
        mv "$TARGET" "$BACKUP"
        info "已备份到 $BACKUP"
    else
        err "取消安装"
    fi
fi

ln -s "$SKILL_SRC" "$TARGET"
info "软链接: $TARGET → $SKILL_SRC"

# ─── 4. 配置 token ───
echo ""
echo "── 4/5 配置检索 token ──"

SECRETS_DIR="$HOME/.config/patent-writer"
SECRETS_FILE="$SECRETS_DIR/secrets.env"

mkdir -p "$SECRETS_DIR"
chmod 700 "$SECRETS_DIR"

CURRENT_DEEPXIV=""
CURRENT_SERPAPI=""
if [ -f "$SECRETS_FILE" ]; then
    CURRENT_DEEPXIV=$(grep '^DEEPXIV_TOKEN=' "$SECRETS_FILE" 2>/dev/null | cut -d= -f2- | tr -d '"' | tr -d "'" || true)
    CURRENT_SERPAPI=$(grep '^SERPAPI_KEY=' "$SECRETS_FILE" 2>/dev/null | cut -d= -f2- | tr -d '"' | tr -d "'" || true)
fi

if [ -n "$CURRENT_DEEPXIV" ] && [ -n "$CURRENT_SERPAPI" ]; then
    info "检测到已有配置: $SECRETS_FILE"
    read -r -p "保留现有 token？[Y/n] " yn
    if [[ "$yn" =~ ^[Nn]$ ]]; then
        CURRENT_DEEPXIV=""
        CURRENT_SERPAPI=""
    fi
fi

if [ -z "$CURRENT_DEEPXIV" ]; then
    echo ""
    echo "deepxiv token（论文检索）"
    echo "  注册地址：https://data.rag.ac.cn/register"
    echo "  注册后从控制台复制 token，留空可跳过（Step 3A 论文检索将不可用）"
    read -r -p "  输入 DEEPXIV_TOKEN: " CURRENT_DEEPXIV
fi

if [ -z "$CURRENT_SERPAPI" ]; then
    echo ""
    echo "SerpAPI key（专利检索，免费 250 次/月）"
    echo "  注册地址：https://serpapi.com/users/sign_up"
    echo "  注册后从 Dashboard 复制 API Key，留空可跳过（Step 3B 专利检索将不可用）"
    read -r -p "  输入 SERPAPI_KEY: " CURRENT_SERPAPI
fi

cat > "$SECRETS_FILE" <<EOF
# patent-writer 检索 token（仅本机使用，不要提交 git）
# 修改后立即生效，无需重启
DEEPXIV_TOKEN=$CURRENT_DEEPXIV
SERPAPI_KEY=$CURRENT_SERPAPI
EOF

chmod 600 "$SECRETS_FILE"
info "Token 写入: $SECRETS_FILE (权限 600)"

if [ -z "$CURRENT_DEEPXIV" ] || [ -z "$CURRENT_SERPAPI" ]; then
    warn "你跳过了部分 token，对应检索能力不可用。"
    warn "之后可手动编辑 $SECRETS_FILE 补全。"
fi

# ─── 5. 收尾 ───
echo ""
echo "── 5/5 验证 ──"

# 验证 skill 可加载
if [ -f "$TARGET/SKILL.md" ]; then
    info "SKILL.md 可读取"
else
    err "SKILL.md 不存在，链接异常"
fi

if [ -x "$TARGET/scripts/generate_docx.py" ] || [ -f "$TARGET/scripts/generate_docx.py" ]; then
    info "generate_docx.py 就绪"
else
    err "generate_docx.py 不存在"
fi

# 检查 mermaid.ink 可达性（10 秒超时）
if curl -s --max-time 10 "https://mermaid.ink/img/Zmxvd2NoYXJ0IFRECiAgICBBLS0+Qg==?type=png" -o /dev/null; then
    info "mermaid.ink 网络可达（流程图自动渲染可用）"
else
    warn "mermaid.ink 不可达，流程图将回退到 kroki.io 或源码占位"
fi

echo ""
echo "╔═══════════════════════════════════════════════════════════╗"
echo "║   ✓ 安装完成！                                            ║"
echo "╚═══════════════════════════════════════════════════════════╝"
echo ""
echo "下一步："
echo "  1. 新开一个 Claude Code 会话"
echo "  2. 输入 \"写专利\" 触发 skill"
echo "  3. 详细使用方法见 USAGE.md"
echo ""
echo "升级 / 改进："
echo "  cd $SKILL_SRC && git pull"
echo "  （软链接会自动指向最新版本，无需重新安装）"
echo ""
