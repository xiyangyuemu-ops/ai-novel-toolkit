#!/usr/bin/env bash
#
# install-modlens.sh — 安装 ModLens（为无视觉模型提供图片理解能力）
#
# 前置:
#   - 需要一个视觉引擎。推荐免费 Gemini API key（https://aistudio.google.com，无需信用卡）
#   - 或使用 Antigravity CLI（免 key，需浏览器登录一次）
#
# 用法:
#   bash install/install-modlens.sh                 # 仅安装 Skill
#   GEMINI_API_KEY=xxx bash install/install-modlens.sh   # 安装并直接配置 Gemini
#
set -euo pipefail

SKILL_DIR="${SKILL_DIR:-$HOME/.pi/agent/skills}"
TMP_DIR="$(mktemp -d)"
trap 'rm -rf "$TMP_DIR"' EXIT

mkdir -p "$SKILL_DIR"

echo "==> 从官方仓库克隆 ModLens"
git clone --depth 1 "https://github.com/liustack/modlens.git" "$TMP_DIR/modlens" 2>/dev/null

if [ -d "$TMP_DIR/modlens/skills/modlens" ]; then
  rm -rf "$SKILL_DIR/modlens"
  cp -R "$TMP_DIR/modlens/skills/modlens" "$SKILL_DIR/modlens"
  echo "    ✓ Skill 已安装到 $SKILL_DIR/modlens"
else
  echo "    ✗ 未找到 skills/modlens，请检查官方仓库结构"
  exit 1
fi

# 视觉引擎配置
if [ -n "${GEMINI_API_KEY:-}" ]; then
  echo "==> 配置 Gemini API 作为视觉引擎"
  bash "$SKILL_DIR/modlens/scripts/run.sh" config set gemini-api.apiKey "$GEMINI_API_KEY"
  bash "$SKILL_DIR/modlens/scripts/run.sh" config set provider gemini-api
  echo "    ✓ 已配置 gemini-api 为默认 provider"
else
  echo ""
  echo "==> 未检测到 GEMINI_API_KEY。"
  echo "    两种方式完成视觉引擎配置："
  echo "    1) 免费 Gemini key（推荐）: https://aistudio.google.com → Get API key"
  echo "       然后执行: bash $SKILL_DIR/modlens/scripts/run.sh config set gemini-api.apiKey <KEY>"
  echo "    2) Antigravity CLI（免 key）: 安装后执行 agy 登录一次"
  echo ""
fi

echo "==> 验证: bash $SKILL_DIR/modlens/scripts/run.sh doctor"
