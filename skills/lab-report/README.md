# lab-report

面向国内高校 Python / 数据科学 / 机器学习课程的实验报告自动化 Skill：把实验指导书、原始数据和报告母版放入实验目录后，由 AI 助手自动完成**数据探查 → 编写并运行实验脚本 → 生成高清图表与 CSV → 撰写零编造实验正文 → 自动装配 Word（`.docx`）/ PDF（及可选 `.ipynb`）并逐页自检排版质量**。

> 安装方式请见仓库根 [`README.md`](../../README.md)（支持 `npx skills add zzstar101/skills --skill lab-report` 或手动复制）。

---

## 适用范围与默认约定

- **模板支持**：默认匹配国内高校常见的 `.doc`/`.docx` 实验报告母版（6 项封面字段 + 「一、实验目的 / 二、实验过程 / 三、实验小结」表格结构）；若实验目录无母版，可通过 `--standalone` 自动生成标准 A4 版式。
- **目录结构**：原始下发文件保持只读，脚本、章节正文和中间构建产物统一写入 `<实验目录>/源码/`，图表与统计表写入 `<实验目录>/figs/`。
- **跨平台**：支持 macOS / Windows / Linux。

---

## 1. 环境准备

下文以 `<SKILL_DIR>` 表示你实际安装后的 `lab-report` 目录（例如项目级 `.agents/skills/lab-report` 或全局 `~/.agents/skills/lab-report`）。

### 1.1 Python 依赖

建议在课程项目的虚拟环境中安装脚本依赖（避免触发 macOS / Linux 的 PEP 668 系统 Python 限制）：

```bash
# 创建并激活课程项目虚拟环境（macOS / Linux）
python3 -m venv .venv
source .venv/bin/activate

# 安装 lab-report 脚本依赖
python -m pip install -r <SKILL_DIR>/requirements.txt

# 若你的课程涉及机器学习/科学计算，按需补充安装
python -m pip install scikit-learn scipy
```

（若使用 `uv`，也可用 `uv pip install -r <SKILL_DIR>/requirements.txt`；其中 `build_report.py` 内置了 PEP 723 依赖声明，支持直接 `uv run <SKILL_DIR>/scripts/build_report.py ...` 独立运行。）

### 1.2 LibreOffice（推荐）

用于自动转换旧版 `.doc` 母版、导出 PDF 以及执行多遍排版几何自检：

- **macOS**：`brew install --cask libreoffice`
- **Windows**：`winget install TheDocumentFoundation.LibreOffice`
- **Linux**：`sudo apt install libreoffice`

### 1.3 验证环境

```bash
python3 <SKILL_DIR>/scripts/inspect_lab.py --check-env
```

---

## 2. 配置个人封面档案（可选，整学期复用）

复制 [`assets/profile.example.json`](./assets/profile.example.json) 到课程根目录（如 `ML/profile.json`）或 `~/.config/lab-report/profile.json`，填入你的个人信息：

```json
{
  "cover": {
    "course": "机器学习原理与应用",
    "major": "计算机科学与技术",
    "class": "25计科1班",
    "student_id": "202500000001",
    "name": "你的姓名",
    "teacher": "任课教师姓名"
  },
  "group": "单人组",
  "output_pattern": "{student_id}-{name}-{exp_label}-《{exp_title}》实验报告.docx"
}
```

> 若未提前创建 `profile.json`，首次运行时 AI 助手也会主动询问封面字段。

---

## 3. 使用方式

1. 将老师下发的实验指导书（`.docx` / `.doc` / `.pdf`）、报告母版（`.doc` / `.docx`，可选）和数据集（`.csv` / `.xlsx` 等）放进新的实验目录（例如 `实验十/`）。
2. 在任意支持 Agent Skills 的 AI 助手中直接说：
   - `用 lab-report skill 完成 实验十/ 的实验和实验报告`
   - 或直接：`帮我完成 实验十/ 的实验报告`

---

## 4. 自带工具脚本

| 脚本 | 作用 |
| --- | --- |
| [`scripts/inspect_lab.py`](./scripts/inspect_lab.py) | 环境检查（`--check-env`）、提取指导书正文与表格、定位母版、自动探测 CSV 编码与异常头行 |
| [`scripts/build_report.py`](./scripts/build_report.py) | 通用 Word/PDF 排版装配与多遍自检（支持学校母版、`--standalone` 无母版版式与 `--demo` 流水线自测；支持 `uv run`） |
| [`scripts/render_notebook.py`](./scripts/render_notebook.py) | 将 `# %%` 分节脚本渲染成 Jupyter Notebook 风格的「代码 + 输出」高清截图 |
| [`scripts/make_notebooks.py`](./scripts/make_notebooks.py) | 无需 `ipykernel`，执行 `# %%` 分节脚本并生成带 stdout 与内嵌 PNG 的 `.ipynb` |

更多写作规范与跨平台排错见 [`references/writing_and_spec.md`](./references/writing_and_spec.md) 与 [`references/troubleshooting.md`](./references/troubleshooting.md)。
