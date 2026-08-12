#!/usr/bin/env bash
#
# verify.sh — 自检当前环境：Pi、Skill、可选工具是否就位
#
set -uo pipefail

SKILL_DIR="${SKILL_DIR:-$HOME/.pi/agent/skills}"
FAIL=0

echo "=== 终端环境 ==="
if command -v pi >/dev/null 2>&1; then
  echo "  ✓ Pi CLI: $(pi --version 2>/dev/null | head -1)"
elif [ -d "$HOME/.pi" ]; then
  echo "  ✓ Pi 配置目录存在（桌面版）: $HOME/.pi"
else
  echo "  ✗ 未检测到 Pi（可安装: https://github.com/badlogic/pi-mono）"
fi

echo ""
echo "=== 核心 Skill（$SKILL_DIR）==="
for s in produce-long-form-novel humanizer h3-prompt-writing modlens; do
  if [ -f "$SKILL_DIR/$s/SKILL.md" ]; then
    echo "  ✓ $s"
  else
    echo "  ✗ $s（缺失，运行 bash install/install-core.sh）"
    FAIL=1
  fi
done

echo ""
echo "=== 可选工具 ==="
command -v ffmpeg >/dev/null 2>&1 && echo "  ✓ ffmpeg" || echo "  - ffmpeg（未安装，ModLens 视频/音频处理需要）"
command -v uv >/dev/null 2>&1 && echo "  ✓ uv" || echo "  - uv（未安装，Qwen-MM-Plugins 需要）"
[ -f "$HOME/.modlens/config.json" ] && echo "  ✓ ModLens 配置存在" || echo "  - ModLens 未配置视觉引擎"

echo ""
if [ "$FAIL" -eq 0 ]; then
  echo "✅ 核心环境就绪。在 Pi 中 /reload 后即可使用各 Skill。"
else
  echo "⚠️  有缺失项，请按提示补装。"
fi
exit "$FAIL"
