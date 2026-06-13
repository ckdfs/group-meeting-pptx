# VS Code Copilot Agent Skills Adapter

## Install

User-level install:

```bash
git clone https://github.com/ckdfs/group-meeting-pptx.git ~/.copilot/skills/group-meeting-pptx
```

Generic user-level install for skills-compatible agents:

```bash
git clone https://github.com/ckdfs/group-meeting-pptx.git ~/.agents/skills/group-meeting-pptx
```

Project-level install options:

```bash
git clone https://github.com/ckdfs/group-meeting-pptx.git .github/skills/group-meeting-pptx
git clone https://github.com/ckdfs/group-meeting-pptx.git .agents/skills/group-meeting-pptx
```

Or, from an existing checkout:

```bash
./install.sh copilot
./install.sh agents
```

## Invoke

Ask in natural language, for example:

```text
Create a dense lab group meeting PowerPoint from these notes, keeping all
equations and tables editable where possible.
```

The skill name in frontmatter must match the parent directory:
`group-meeting-pptx`.

## Notes

Copilot Agent Skills and other Agent Skills consumers should treat `SKILL.md` as
the primary instructions and load `references/` only as needed. Scripts should be
run from the user workspace, with script paths resolved from this skill
directory.

