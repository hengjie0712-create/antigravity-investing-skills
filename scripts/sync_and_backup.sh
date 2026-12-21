#!/usr/bin/env bash
set -euo pipefail

# Antigravity 手搓技能一键同步、安全扫描与 GitHub 大版本备份脚本
# 用法:
#   ./scripts/sync_and_backup.sh                        # 仅同步并提交推送
#   ./scripts/sync_and_backup.sh stock-rating-v4.0      # 同步 + 冻结 releases/ 快照 + 打 tag + 推送

REPO_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)"
WS_ROOT="${ANTIGRAVITY_WS_ROOT:-/Users/hengjie/Documents/投研工作台}"
GEMINI_CFG="${GEMINI_CONFIG_DIR:-/Users/hengjie/.gemini/config}"
RELEASE_NAME="${1:-}"
TODAY="$(date +%Y-%m-%d)"

RSYNC_OPTS=(-a --delete --exclude '.DS_Store' --exclude '__pycache__' --exclude '*.pyc' --exclude '.venv' --exclude '.env' --exclude '.env.*' --exclude '*.log' --exclude 'qa' --exclude '_tmp')

echo "[1/5] 同步 6 项手搓技能、agent-hub 插件与规则..."
mkdir -p "$REPO_DIR/skills" "$REPO_DIR/plugins" "$REPO_DIR/rules" "$REPO_DIR/releases"

for s in stock-rating reverse-dcf cas-3-statement-model earnings-and-thesis sector-and-comps; do
  SRC="$WS_ROOT/01_公司研究/.agents/skills/$s/"
  DST="$REPO_DIR/skills/$s/"
  if [ -d "$SRC" ]; then
    mkdir -p "$DST"
    rsync "${RSYNC_OPTS[@]}" "$SRC" "$DST"
    echo "  ✓ skills/$s"
  else
    echo "  ! 未找到源目录: $SRC" >&2
    exit 1
  fi
done

PATTERN_SRC="$WS_ROOT/02_专题研究/投资模式识别研究/03_模式识别框架技能/"
if [ -d "$PATTERN_SRC" ]; then
  mkdir -p "$REPO_DIR/skills/industry-cycle-pattern-recognition"
  rsync "${RSYNC_OPTS[@]}" "$PATTERN_SRC" "$REPO_DIR/skills/industry-cycle-pattern-recognition/"
  echo "  ✓ skills/industry-cycle-pattern-recognition"
else
  echo "  ! 未找到源目录: $PATTERN_SRC" >&2
  exit 1
fi

HUB_SRC="$GEMINI_CFG/plugins/agent-hub/"
if [ -d "$HUB_SRC" ]; then
  mkdir -p "$REPO_DIR/plugins/agent-hub"
  rsync "${RSYNC_OPTS[@]}" "$HUB_SRC" "$REPO_DIR/plugins/agent-hub/"
  echo "  ✓ plugins/agent-hub"
else
  echo "  ! 未找到源目录: $HUB_SRC" >&2
  exit 1
fi

[ -f "$GEMINI_CFG/GEMINI.md" ] && cp "$GEMINI_CFG/GEMINI.md" "$REPO_DIR/rules/global_GEMINI.md" && echo "  ✓ rules/global_GEMINI.md"
[ -f "$WS_ROOT/01_公司研究/GEMINI.md" ] && cp "$WS_ROOT/01_公司研究/GEMINI.md" "$REPO_DIR/rules/workspace_01_company_GEMINI.md" && echo "  ✓ rules/workspace_01_company_GEMINI.md"

if [ -n "$RELEASE_NAME" ]; then
  echo "[2/5] 冻结历史版本快照: releases/${RELEASE_NAME}_${TODAY}/"
  REL_DIR="$REPO_DIR/releases/${RELEASE_NAME}_${TODAY}"
  mkdir -p "$REL_DIR/stock-rating"
  rsync "${RSYNC_OPTS[@]}" "$REPO_DIR/skills/stock-rating/" "$REL_DIR/stock-rating/"
  if [ -d "$WS_ROOT/01_公司研究/_技能评估" ]; then
    mkdir -p "$REL_DIR/evaluation_docs"
    cp "$WS_ROOT/01_公司研究/_技能评估/"*.md "$REL_DIR/evaluation_docs/" 2>/dev/null || true
  fi
else
  echo "[2/5] 未指定发布名称，跳过 releases/ 冻结。"
fi

echo "[3/5] 执行敏感信息与垃圾文件安全扫描..."
BAD_FILES="$(find "$REPO_DIR" -not -path '*/.git/*' \( -name '.DS_Store' -o -name '.env' -o -name '.env.*' -o -name '*.pem' -o -name '*.key' -o -name '__pycache__' -o -name '.venv' \))"
if [ -n "$BAD_FILES" ]; then
  echo "[ERROR] 检出禁止提交文件:" >&2
  echo "$BAD_FILES" >&2
  exit 2
fi

SECRET_HITS="$(grep -rnE --exclude-dir=.git --exclude='echarts.min.js' --exclude='sync_and_backup.sh' \
  '(BEGIN [A-Z ]*PRIVATE KEY|sk-[A-Za-z0-9]{20,}|ghp_[A-Za-z0-9]{20,}|github_pat_[A-Za-z0-9_]{20,}|AKIA[0-9A-Z]{16})' \
  "$REPO_DIR" || true)"
if [ -n "$SECRET_HITS" ]; then
  echo "[ERROR] 检出疑似真实密钥/Token，已中止提交:" >&2
  echo "$SECRET_HITS" >&2
  exit 2
fi
echo "  ✓ 安全扫描通过（0 敏感文件、0 密钥泄露）"

echo "[4/5] Git 提交与打标签..."
cd "$REPO_DIR"
git add -A
if git diff --cached --quiet; then
  echo "  ℹ 无文件变更，跳过 commit。"
else
  MSG="chore(backup): sync handcrafted skills (${TODAY})"
  [ -n "$RELEASE_NAME" ] && MSG="release(${RELEASE_NAME}): backup all handcrafted skills and freeze ${RELEASE_NAME} (${TODAY})"
  git commit -m "$MSG"
fi

if [ -n "$RELEASE_NAME" ]; then
  if git rev-parse "$RELEASE_NAME" >/dev/null 2>&1; then
    echo "  ℹ Tag '$RELEASE_NAME' 已存在，跳过重打。"
  else
    git tag -a "$RELEASE_NAME" -m "Release backup: $RELEASE_NAME ($TODAY)"
    echo "  ✓ 已创建标签: $RELEASE_NAME"
  fi
fi

echo "[5/5] 尝试推送至 GitHub 远端..."
if git ls-remote origin >/dev/null 2>&1; then
  git push -u origin main --tags
  echo "[OK] 已成功推送至 GitHub 远端！"
else
  echo "[WARN] 远端仓库尚不可达或未创建（origin=$(git remote get-url origin)），本地提交与标签已安全保存。"
  echo "       请确认 GitHub 仓库已创建后执行: git -C \"$REPO_DIR\" push -u origin main --tags"
  exit 0
fi
