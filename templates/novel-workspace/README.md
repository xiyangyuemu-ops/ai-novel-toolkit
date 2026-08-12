# 小说项目模板（novel-workspace）

使用 `produce-long-form-novel` Skill 时，把本目录复制为你的作品目录：

```bash
cp -R templates/novel-workspace novels/我的第一本小说
```

## 目录结构

```
novel-workspace/
├── novel-state.yaml        # 创作状态索引（Skill 自动维护，不要手改）
├── production/             # 生产产物：章节、审校、导出
│   ├── chapters/           # 章节正文（Markdown）
│   └── exports/            # 导出文件（TXT/EPUB）
└── references/             # 参考资料（拆书、世界观、写作偏好）
```

## novel-state.yaml 示例

```yaml
# 这是状态文件的极简示例；实际内容由 Skill 在首次初始化时生成。
# 不要手动创建它——让 Skill 初始化工作区：
#   python3 scripts/novelctl.py init --title "书名" .
title: 我的第一本小说
schema_version: 3
created_at: 2026-01-01T00:00:00Z
director:
  status: idle
protected_artifacts: []
```

## 约定

- 章节正文用 Markdown，一章一个文件，`chapters/chapter-001.md` 命名；
- 用户的直接编辑（手改的正文、偏好说明）视为受保护内容，AI 不会擅自覆盖；
- 需要导出成稿时，使用 Skill 的 `export` 流程生成 TXT/EPUB。
