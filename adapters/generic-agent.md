# Generic Agent Adapter

Use this adapter when the agent does not have native Agent Skills discovery.

## Instruction to Give the Agent

```text
You have access to a reusable skill directory named group-meeting-pptx.

Before building or editing a group meeting PowerPoint deck, read:
1. SKILL.md
2. references/workflow.md and references/examples.md
3. references/local-style.md
4. references/formulas.md
5. references/qa-checklist.md when validating output

Resolve assets/ and scripts/ relative to the skill directory. Use the bundled
template at assets/template.pptx unless I explicitly provide a newer template.
Use scripts/deckbuilder.py and scripts/example_build.py rather than rebuilding
slide masters from scratch. Render math with scripts/render_math_assets.py and
validate the final deck with scripts/qa_render.py when the required system tools
are available.
```

## Minimum Files to Provide

If the agent cannot access this whole repository, provide these files together:

- `SKILL.md`
- `assets/` including template.pptx and examples/
- `references/`
- `scripts/`
- `requirements.txt`

The skill is not complete without the template and scripts.

