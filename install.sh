#!/usr/bin/env bash
# 一键安装 Myluck-ppt-auto-deck（macOS / Linux / Git Bash）
# 用法：bash install.sh [--target claude|agents|cursor|all] [--dest 自定义skills目录] [--deps] [--dry-run]
set -euo pipefail

NAME="Myluck-ppt-auto-deck"
SRC="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
TARGET="claude"
DEST=""
DRY=0
DEPS=0
ITEMS=(SKILL.md README.md PROMPT_新手直接复制版.md LICENSE requirements.txt scripts examples)

usage() {
  cat <<EOF
一键安装 $NAME
  --target claude   安装到 ~/.claude/skills（默认，Claude Code）
  --target agents   安装到 ~/.agents/skills（Codex 等通用目录）
  --target cursor   安装到 ~/.cursor/skills（Cursor）
  --target all      以上三处都装
  --dest 目录       安装到自定义 skills 目录
  --deps            同时用 pip 安装依赖
  --dry-run         只演示要做什么，不写入任何文件
EOF
}

while [ $# -gt 0 ]; do
  case "$1" in
    --target) [ $# -ge 2 ] || { echo "错误：--target 缺少取值" >&2; exit 2; }; TARGET="$2"; shift 2 ;;
    --dest) [ $# -ge 2 ] || { echo "错误：--dest 缺少取值" >&2; exit 2; }; DEST="$2"; shift 2 ;;
    --deps) DEPS=1; shift ;;
    --dry-run) DRY=1; shift ;;
    -h|--help) usage; exit 0 ;;
    *) echo "错误：不认识的参数 $1" >&2; usage >&2; exit 2 ;;
  esac
done

[ -f "$SRC/SKILL.md" ] || { echo "错误：请在完整的仓库目录里运行本脚本" >&2; exit 2; }

ROOTS=()
if [ -n "$DEST" ]; then
  ROOTS+=("$DEST")
else
  case "$TARGET" in
    claude|agents|cursor) ROOTS+=("$HOME/.$TARGET/skills") ;;
    all) ROOTS+=("$HOME/.claude/skills" "$HOME/.agents/skills" "$HOME/.cursor/skills") ;;
    *) echo "错误：--target 只能是 claude、agents、cursor 或 all" >&2; exit 2 ;;
  esac
fi

for root in "${ROOTS[@]}"; do
  dir="$root/$NAME"
  if [ -d "$dir" ] && [ "$(cd "$dir" && pwd -P)" = "$(cd "$SRC" && pwd -P)" ]; then
    echo "已在目标位置，无需安装：$dir"
    continue
  fi
  if [ "$DRY" = 1 ]; then
    echo "[演练] 将安装到：$dir"
    if [ -e "$dir" ]; then echo "[演练] 已有同名 Skill，会先备份到：$(dirname "$root")/skills-backup/"; fi
    for item in "${ITEMS[@]}"; do echo "[演练]   复制 $item"; done
    continue
  fi
  if [ -e "$dir" ]; then
    backup="$(dirname "$root")/skills-backup/$NAME-$(date +%Y%m%d-%H%M%S)-$$"
    mkdir -p "$(dirname "$backup")"
    mv "$dir" "$backup"
    echo "旧版本已备份到：$backup"
  fi
  mkdir -p "$dir"
  for item in "${ITEMS[@]}"; do cp -R "$SRC/$item" "$dir/"; done
  find "$dir" -name "__pycache__" -type d -prune -exec rm -rf {} +
  echo "安装完成：$dir"
done

if [ "$DEPS" = 1 ]; then
  if [ "$DRY" = 1 ]; then
    echo "[演练] 将运行：python3 -m pip install -r requirements.txt"
  else
    PY="$(command -v python3 || command -v python || true)"
    [ -n "$PY" ] || { echo "错误：没有找到 Python，请先安装 Python 3.9 或更高版本" >&2; exit 2; }
    "$PY" -m pip install -r "$SRC/requirements.txt"
  fi
fi

if [ "$DRY" = 1 ]; then
  echo "演练结束，没有写入任何文件。"
else
  echo "重启 AI 工具后，直接说出需求即可触发 $NAME。"
fi
