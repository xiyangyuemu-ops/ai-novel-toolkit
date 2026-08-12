# AI Novel Toolkit

面向中文长篇小说作者的**本地 AI 创作环境工具箱**：用一条命令把写作、去 AI 味、读图、视频 prompt 四类能力装进 Pi（或任何支持 Agent Skills 的终端）。

本项目本身不包含任何模型，也不复制第三方 Skill 的代码——所有组件都从各自官方仓库安装，本仓库提供的是**原创的编排脚本、项目模板和使用文档**。

## 为什么需要它

用 AI 写长篇的常见痛点：

1. **能力分散**——写正文、去 AI 味、读图、生成视频 prompt 各需要一个工具，安装方式各不相同；
2. **AI 味重**——模型生成的章节常有模板感、破折号滥用、空泛表达；
3. **缺少工程化**——没有目录模板、没有状态管理、没有可复现的安装流程。

本项目把四类能力收敛为可复现的安装脚本 + 项目模板，让你从「灵感」到「成稿」都在同一套工作流里完成。

## 快速开始

```bash
# 1. 安装核心创作环境（需要 Pi 或任意支持 Agent Skills 的终端）
bash install/install-core.sh

# 2. （可选）配置图片理解能力，需要免费 Gemini API key
bash install/install-modlens.sh

# 3. 验证安装
bash scripts/verify.sh
```

安装完成后，在 Pi 会话中即可使用对应 Skill：

| Skill | 来源（官方仓库） | 用途 |
| :--- | :--- | :--- |
| `produce-long-form-novel` | [ExplosiveCoderflome/ani-book-skill](https://github.com/ExplosiveCoderflome/ani-book-skill) | 长篇小说生产：规划、章节、审校、导出 |
| `humanizer` | [blader/humanizer](https://github.com/blader/humanizer) | 去除 AI 写作痕迹，保留事实与笔风 |
| `h3-prompt-writing` | [MiniMax-AI/MiniMax-H3](https://github.com/MiniMax-AI/MiniMax-H3) | 编写海螺 H3 视频生成 Prompt |
| `modlens` | [liustack/modlens](https://github.com/liustack/modlens) | 为无视觉模型提供图片理解（OCR/版面/语义） |

## 目录结构

```
ai-novel-toolkit/
├── install/                 # 安装脚本（幂等，可重复运行）
│   ├── install-core.sh      # 安装小说写作 + humanizer + H3 prompt 三个 Skill
│   └── install-modlens.sh   # 安装 ModLens 并引导配置视觉引擎
├── templates/
│   └── novel-workspace/     # 小说项目模板（章节/角色/大纲目录 + 状态文件示例）
├── docs/
│   ├── workflow-guide.md    # 从灵感到成稿的完整工作流
│   └── security.md          # Skill 权限与密钥管理建议
├── examples/
│   └── humanize-before-after.md  # humanizer 处理前后对比示例
├── scripts/
│   └── verify.sh            # 环境自检（Pi、Skill 是否就位）
└── README.md
```

## 环境要求

- macOS 或 Linux（Windows 建议 WSL2）
- Python 3.9+（ModLens 需要 3.10+，脚本会自动选择可用版本）
- Node.js 20+（部分 Skill 的 CLI 通过 npx 运行）
- [Pi](https://github.com/badlogic/pi-mono) 或任何支持 Agent Skills 标准的终端

## 安全说明

- 所有安装脚本只从**官方 GitHub 仓库**拉取，不做任何修改后再分发；
- 安装的 Skill 会获得你的终端执行权限，使用前请阅读其各自的 README；
- API Key（如 Gemini）仅写入本地配置文件（`~/.modlens/config.json`，权限 0600），不会上传；
- 详见 [docs/security.md](docs/security.md)。

## License

MIT License — 详见 [LICENSE](LICENSE)。
