# group-meeting-pptx

A Codex skill for building formula-heavy research group meeting PowerPoint decks
in a fixed institutional lab-update style.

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

Clone this repository into your Codex skills directory:

```bash
mkdir -p ~/.codex/skills
git clone https://github.com/ckdfs/group-meeting-pptx.git ~/.codex/skills/group-meeting-pptx
```

If your Codex setup uses a different skills root, clone the repository there
instead. The directory name should remain `group-meeting-pptx`.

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

In Codex, ask for the skill by name, for example:

```text
Use $group-meeting-pptx to build a research group meeting deck from my notes,
figures, and formulas.
```

The skill's default workflow is documented in `SKILL.md`. The shortest version:

1. Start from `assets/template.pptx`.
2. Plan the deck using `references/workflow.md`.
3. Render all formulas with `scripts/render_math_assets.py`.
4. Build the deck by adapting `scripts/example_build.py`.
5. Let `TemplateDeck.save()` run the PPTX cleaner.
6. Render and inspect the result with `scripts/qa_render.py`.

## Repository Layout

```text
.
├── SKILL.md
├── agents/
│   └── openai.yaml
├── assets/
│   └── template.pptx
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

`assets/template.pptx` contains institutional visual chrome. Before publishing
this repository publicly or reusing the template outside its original context,
confirm that you have permission to redistribute those visual assets.

No open-source license is included yet. Add a license only after deciding what
rights should apply to the code, documentation, and bundled PowerPoint template.

