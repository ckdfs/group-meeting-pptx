# group-meeting-pptx

An Agent Skill for building formula-heavy research group meeting PowerPoint
decks in a fixed institutional lab-update style.

This repository is a complete skill directory. It includes the prompt
instructions, a clean bundled PowerPoint template, reference notes, and helper
scripts for cloning template slides, rendering LaTeX math as PNG assets, cleaning
PowerPoint OOXML, and rendering decks for visual QA.

## What it does

- Builds new decks inside a copied institutional PowerPoint template instead of
  redrawing the theme from scratch.
- Keeps dense technical slides in the local group-meeting style: 4:3 layout,
  red title bar, formula-heavy content, native editable PowerPoint tables, and
  LaTeX-rendered math images.
- Provides helper scripts for:
  - inspecting and duplicating template slides
  - rendering formulas with Times-style LaTeX math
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
2. Plan the deck using `references/workflow.md`.
3. Render all formulas with `scripts/render_math_assets.py`.
4. Build the deck by adapting `scripts/example_build.py`.
5. Let `TemplateDeck.save()` run the PPTX cleaner.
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
│   └── template.pptx
├── install.sh
├── requirements.txt
├── references/
│   ├── formulas.md
│   ├── local-style.md
│   ├── qa-checklist.md
│   └── workflow.md
└── scripts/
    ├── deckbuilder.py
    ├── example_build.py
    ├── fix_shape_ids.py
    ├── mathmark.py
    ├── qa_render.py
    └── render_math_assets.py
```

## Template and License Note

This repository is distributed under the MIT License; see `LICENSE`.

`assets/template.pptx` contains institutional visual chrome and is included with
permission for redistribution as part of this skill. Institutional names, logos,
and visual identity elements remain the property of their respective owners. See
`NOTICE` for the template-specific redistribution note.
