# Skills

遵循 [Agent Skills](https://agentskills.io) 开放规范的可复用 AI Agent Skills 集合，兼容 Antigravity、Claude Code、Codex、Cursor 等支持 `SKILL.md` 的 AI 编程助手。

## 快速安装

### 使用 `skills` CLI（推荐）

```bash
# 查看本仓库包含的所有 Skills
npx skills add zzstar101/skills --list

# 安装指定 Skill 到当前项目
npx skills add zzstar101/skills --skill lab-report

# 或全局安装（所有项目可用）
npx skills add zzstar101/skills --skill lab-report -g
```

### 手动安装

将 `skills/<skill-name>` 复制到你的 Agent 技能目录即可：

- **项目级**：`.agents/skills/`（或工具对应的 `.claude/skills/`、`.cursor/skills/`）
- **全局级**：`~/.agents/skills/`（或 Antigravity 的 `~/.gemini/config/skills/`、Claude Code 的 `~/.claude/skills/`）

```bash
git clone --depth 1 https://github.com/zzstar101/skills.git /tmp/zzstar101-skills
mkdir -p .agents/skills
cp -R /tmp/zzstar101-skills/skills/lab-report .agents/skills/
```

---

## 已收录 Skills

| Skill | 适用场景 | 额外依赖 | 文档 |
| --- | --- | --- | --- |
| **lab-report** | 自动完成国内高校 Python / 数据科学 / 机器学习课程实验与报告：勘察指导书与数据 → 编写并运行实验脚本 → 生成图表与 CSV → 撰写工程化正文 → 装配 Word (`.docx`) / PDF / 可选 `.ipynb` 并多遍排版自检（支持学校 `.doc`/`.docx` 母版与 `--standalone` 无母版模式） | Python 3.10+、可选 LibreOffice | [SKILL.md](./skills/lab-report/SKILL.md) · [使用指南](./skills/lab-report/README.md) |

> 各 Skill 的依赖安装、配置项与使用示例请查看对应目录下的 `README.md`。

---

## 目录规范

本仓库按 Agent Skills 规范组织，后续新增 Skill 统一遵循以下结构：

```text
skills/
└── <skill-name>/
    ├── SKILL.md          # 必需：Agent 指令与元数据（YAML frontmatter）
    ├── README.md         # 可选：面向用户的环境配置与使用说明
    ├── scripts/          # 可选：辅助执行脚本
    ├── references/       # 可选：按需加载的详细规范与排错文档
    └── assets/           # 可选：配置模板与静态资源
```

## License

[MIT](./LICENSE)
