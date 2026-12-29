# group-meeting-pptx

每个问题从已有结果或实际需求讲起，结尾用证据回答最初的问题。应用调研结合原文装置图说明实验方法。描述协作实验时，区分研究判断、代理协助、程序执行与仪器读数。参见[正文写法](references/workflow.md)和[逐题试读](references/qa-checklist.md#逐个问题试读)。

同一研究问题跨页时沿用简短标题，实验条件和结论放在正文或图中。封面右下角分为两列，标签左对齐，日期和姓名左对齐。交付前用 `scripts/check_layout.py` 检查首尾页、标题问句和版式。

连续正文按逻辑分段并自动换行，默认 1.5 倍行距、段前 0 磅、段后 6 磅。空间不足时先局部缩小段后间距，再调整行距。[行内变量和上下标](references/formulas.md)随句子一起编辑。独立推导式、行内数学表达式和单元格公式均支持原生 Office Math。编译器随包提供，保留 LaTeX 源和兼容预览。运行 `python scripts/native_math.py 报告.pptx` 可统计原生公式。

新图采用[论文绘图规范](references/figures.md)，运行 `scripts/plot_style.py` 可生成样图。单图保持原比例居中。先判断是否需要查表，确需表格才按内容计算列宽。交付前运行 `python scripts/check_layout.py 报告.pptx`，逐页核查过宽图表和图片变形。

用四份手工组会汇报学习如何讲实验、推导公式、比较器件和安排连续页面。整个仓库就是一个技能目录，模板、去名范例、检索脚本和可编辑示例均随包提供。生成时只需提供本次材料，无须另找历史 PPT 或安装其他技能。

**[下载完整技能 ZIP](https://github.com/ckdfs/group-meeting-pptx/releases/latest/download/group-meeting-pptx.zip)** · [示例 PPTX](assets/examples/demo.pptx) · [选页说明](references/examples.md)

![由内置脚本生成的六页示例](assets/examples/preview.png)

## 安装后试用

解压后将整个 `group-meeting-pptx` 文件夹放入客户端的技能目录。下列命令在解压后的技能目录运行，使用 Python 3.10 或更新版本。

```sh
python -m pip install -r requirements.txt
python scripts/check_bundle.py
python scripts/find_examples.py 频谱 --limit 2
python scripts/find_examples.py --date 20260427 --pages 27-30 --details
python scripts/example_build.py --output ../demo.pptx
python scripts/native_math.py ../demo.pptx
python scripts/check_layout.py ../demo.pptx
```

用浏览器直接打开 `assets/examples/index.html`，按关键词、日期或页码检索，左右键查看连续页面。索引和图片均在本地。命令行脚本根据自己的位置查找资源，可以从任意工作目录调用。内置示例含两张原生图表、一张原生表格和五个原生公式（一个行内、四个独立）。其他报告请用本次实验图和数据重新制作。

| 任务 | 范例 | 可以借鉴的安排 |
|---|---|---|
| 辨认导频谱线 | 20251128 第 8–12 页 | 改变接入条件，引线标在对应谱线旁 |
| 对比仿真条件 | 20251229 第 6–10 页 | 集中介绍设置，固定图位逐页比较 |
| 排查电路噪声 | 20260327 第 3–8 页 | 沿用同一电路，依次计算、选型和复算 |
| 比较多工作点实测 | 20260427 第 27–30 页 | 先看曲线，最后汇总精确读数 |

四稿共 159 页，整理为 36 组内容范例。页面预览保留历史实验数据，已去除个人姓名，未打包原始汇报文件、嵌入对象或讲者备注。历史稿可能包含笔误和渲染重叠，不能作为新实验的证据。内置示例采用虚构数据。

默认采用 4∶3 母版、32 pt 靠左的白色栏目标题、20 pt 正文标题与 14 pt 正文。需要旧版居中栏目标题时调用 `p.banner(title, profile="centered")`。建议安装 Microsoft YaHei（微软雅黑）。字体替换、Office 版本和模型选稿会影响最终显示，需实际渲染检查。

## What it does

- Builds new decks inside a copied institutional PowerPoint template instead of
  redrawing the theme from scratch.
- Keeps dense technical slides in the local group-meeting style: 4:3 layout,
  red title bar, formula-heavy content, native editable PowerPoint tables, and
  editable Office Math with compatibility previews.
- Provides helper scripts for:
  - inspecting and duplicating template slides
  - compiling LaTeX into Office Math
  - placing inline math fragments in Chinese prose
  - repairing generated PPTX packages for Microsoft PowerPoint compatibility
  - rendering contact sheets for visual QA

## Install

Clone this repository into the skills directory for your agent:

```bash
# Claude Code
git clone https://github.com/ckdfs/group-meeting-pptx.git ~/.claude/skills/group-meeting-pptx

# Codex
git clone https://github.com/ckdfs/group-meeting-pptx.git ~/.codex/skills/group-meeting-pptx

# VS Code Copilot Agent Skills
git clone https://github.com/ckdfs/group-meeting-pptx.git ~/.copilot/skills/group-meeting-pptx

# Generic Agent Skills consumers
git clone https://github.com/ckdfs/group-meeting-pptx.git ~/.agents/skills/group-meeting-pptx
```

Or clone once and install symlinks:

```bash
git clone https://github.com/ckdfs/group-meeting-pptx.git
cd group-meeting-pptx
./install.sh claude
./install.sh codex
./install.sh copilot
./install.sh agents
```

For project-local installs:

```bash
./install.sh project-claude /path/to/project
./install.sh project-agents /path/to/project
```

The directory name should remain `group-meeting-pptx`, matching the `name`
frontmatter in `SKILL.md`.

## Agent Compatibility

This repository follows the Agent Skills layout: a directory with `SKILL.md`,
supporting scripts, references, and assets. It is intended to work in:

- Claude Code: install under `~/.claude/skills/` or `.claude/skills/`, then use
  `/group-meeting-pptx`.
- Codex: install under `~/.codex/skills/`, then mention `$group-meeting-pptx` or
  ask naturally for a 组会汇报 / group meeting PPT.
- VS Code Copilot Agent Skills: install under `~/.copilot/skills/`,
  `.github/skills/`, or `.agents/skills/`.
- Generic agents: point the agent at this repository and use
  `adapters/generic-agent.md`.

See `adapters/` for surface-specific notes.

## Dependencies

Python packages:

```bash
python -m pip install -r requirements.txt
```

System tools used by optional build/QA steps:

- A TeX distribution with `latex`, `dvipng`, `newtxtext`, and `newtxmath`
  available on `PATH` for formula rendering.
- LibreOffice (`soffice`) for rendering PPTX to PDF in QA.
- Poppler (`pdftoppm`) for producing per-slide PNGs from QA PDFs.
- Microsoft PowerPoint is recommended for a final manual open check.

## Usage

Ask for the skill by name, for example:

```text
Use $group-meeting-pptx to build a research group meeting deck from my notes,
figures, and formulas.
```

In Claude Code, invoke it as:

```text
/group-meeting-pptx
```

The skill's default workflow is documented in `SKILL.md`. The shortest version:

1. Start from `assets/template.pptx`.
2. Select a sequence with `scripts/find_examples.py` and read `references/examples.md` and `references/workflow.md`.
3. Render display previews with `scripts/render_math_assets.py`.
4. Build the deck by adapting `scripts/example_build.py`.
5. Call `TemplateDeck.save()` to compile Office Math and clean the package. Check formula counts with `scripts/native_math.py` and spacing with `scripts/check_layout.py`.
6. Render and inspect the result with `scripts/qa_render.py`.

When an agent runs bundled scripts, resolve paths from the installed skill
directory. In Claude Code this can be `${CLAUDE_SKILL_DIR}`; for other agents,
use the directory containing `SKILL.md`.

## Repository Layout

```text
.
├── SKILL.md
├── AGENTS.md
├── LICENSE
├── NOTICE
├── adapters/
│   ├── README.md
│   ├── claude-code.md
│   ├── codex.md
│   ├── copilot-vscode.md
│   └── generic-agent.md
├── agents/
│   └── openai.yaml
├── assets/
│   ├── template.pptx
│   └── examples/  (index.html, index.js, pages/, demo.pptx, equations/)
├── install.sh
├── requirements.txt
├── references/
│   ├── examples.md
│   ├── figures.md
│   ├── formulas.md
│   ├── local-style.md
│   ├── qa-checklist.md
│   └── workflow.md
└── scripts/
    ├── check_bundle.py
    ├── check_layout.py
    ├── compare_style.py
    ├── find_examples.py
    ├── deckbuilder.py
    ├── editable.py
    ├── example_build.py
    ├── fix_shape_ids.py
    ├── mathmark.py
    ├── native_math.py
    ├── omml/  (Office Math compiler and MIT license)
    ├── plot_style.py
    ├── qa_render.py
    └── render_math_assets.py
```

## Template and License Note

This repository is distributed under the MIT License; see `LICENSE`.

`assets/template.pptx` contains institutional visual chrome and is included with
permission for redistribution as part of this skill. Institutional names, logos,
and visual identity elements remain the property of their respective owners. See
`NOTICE` for the template-specific redistribution note.
