#!/usr/bin/env bash
#
# install-core.sh — 安装 AI 小说创作核心 Skill（幂等，可重复运行）
#
# 安装的 Skill（均来自官方仓库，本脚本只做「下载 + 放置」）:
#   1. produce-long-form-novel  — 长篇小说生产（灵感→规划→章节→审校→导出）
#   2. humanizer                — 去除 AI 写作痕迹
#   3. h3-prompt-writing        — MiniMax H3 视频 Prompt 编写
#
# 目标目录: ~/.pi/agent/skills/ （Pi 的全局 Skill 目录）
# 若使用其他终端，可先设置 SKILL_DIR 环境变量覆盖。
#
set -euo pipefail

SKILL_DIR="${SKILL_DIR:-$HOME/.pi/agent/skills}"
TMP_DIR="$(mktemp -d)"
trap 'rm -rf "$TMP_DIR"' EXIT

mkdir -p "$SKILL_DIR"

clone_skill() {
  local repo="$1"       # owner/repo
  local subpath="$2"    # 仓库内的 skill 路径（相对根目录）
  local dest="$3"       # 目标目录名
  local branch="${4:-main}"

  echo "==> [$dest] 从官方仓库克隆: $repo"
  git clone --depth 1 "https://github.com/$repo.git" "$TMP_DIR/$dest" 2>/dev/null

  if [ -d "$TMP_DIR/$dest/$subpath" ]; then
    rm -rf "$SKILL_DIR/$dest"
    cp -R "$TMP_DIR/$dest/$subpath" "$SKILL_DIR/$dest"
    rm -rf "$SKILL_DIR/$dest/.git"
    echo "    ✓ 已安装到 $SKILL_DIR/$dest"
  else
    echo "    ✗ 未找到 $subpath，跳过（请检查官方仓库结构是否有变化）"
  fi
}

echo "==> 目标 Skill 目录: $SKILL_DIR"

clone_skill "ExplosiveCoderflome/ani-book-skill" "." "produce-long-form-novel"
clone_skill "blader/humanizer" "." "humanizer"
clone_skill "MiniMax-AI/MiniMax-H3" "skills/h3-prompt-writing" "h3-prompt-writing"

echo ""
echo "==> 安装完成。请在 Pi 会话中执行 /reload 让 Skill 生效。"
echo "==> 验证: bash scripts/verify.sh"
