# Claude Code Adapter

## Install

Personal install:

```bash
git clone https://github.com/ckdfs/group-meeting-pptx.git ~/.claude/skills/group-meeting-pptx
```

Or, from an existing checkout:

```bash
./install.sh claude
```

Project-local install:

```bash
mkdir -p /path/to/project/.claude/skills
git clone https://github.com/ckdfs/group-meeting-pptx.git /path/to/project/.claude/skills/group-meeting-pptx
```

## Invoke

```text
/group-meeting-pptx
```

Claude Code discovers the skill from `~/.claude/skills/` or
`.claude/skills/`. The directory name becomes the slash command.

## Path Rule

When Claude Code needs a bundled script, resolve it from the skill directory.
Claude Code supports `${CLAUDE_SKILL_DIR}` in skill content, so commands can be
written as:

```bash
python "${CLAUDE_SKILL_DIR}/scripts/render_math_assets.py" formulas.json --output-dir math --font-size 14
python "${CLAUDE_SKILL_DIR}/scripts/qa_render.py" deck.pptx
```

If Claude is adapting `scripts/example_build.py`, keep its imports pointed at
the bundled `scripts/` directory. `deckbuilder.bundled_template()` already
resolves `assets/template.pptx` relative to the installed skill.

## Permissions

This skill needs file reads/writes and shell execution for Python, LaTeX,
LibreOffice, and Poppler commands. Do not pre-approve broad permissions in the
skill itself; let the user or workspace trust model decide.

