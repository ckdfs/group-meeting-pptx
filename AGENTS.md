# Agent Instructions

This repository is itself an Agent Skill. When adapting or using it, treat the
repository root as the skill directory.

- Read `SKILL.md` first. It is the canonical task workflow.
- Resolve `assets/`, `references/`, and `scripts/` relative to the skill
  directory, not relative to the user's working project.
- Prefer the bundled scripts over reimplementing PPTX duplication, math
  rendering, table placement, or QA rendering.
- Keep generated decks, rendered formula PNGs, PDFs, and QA images outside this
  repository unless they are intentional examples.
- Do not add private lab content to `assets/template.pptx`; the bundled template
  should remain clean and reusable.

