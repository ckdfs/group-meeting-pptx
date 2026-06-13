# Adapter Notes

The core skill is the repository root: `SKILL.md` plus the bundled `assets/`,
`references/`, and `scripts/` directories.

These adapter notes explain how to install and invoke the same skill directory in
different agent environments. They do not replace `SKILL.md`; they tell each
agent how to find and run it.

## Adapter Matrix

| Agent surface | Recommended install target | Invocation |
| --- | --- | --- |
| Claude Code | `~/.claude/skills/group-meeting-pptx` | `/group-meeting-pptx` |
| Codex | `~/.codex/skills/group-meeting-pptx` | `$group-meeting-pptx` or natural language |
| VS Code Copilot Agent Skills | `~/.copilot/skills/group-meeting-pptx` or `.github/skills/group-meeting-pptx` | natural language or skills UI |
| Generic Agent Skills consumers | `~/.agents/skills/group-meeting-pptx` or project `.agents/skills/group-meeting-pptx` | natural language |
| Non-skill agents | any checked-out directory | paste or reference `adapters/generic-agent.md` |

Use `./install.sh <target>` from the repository root for symlink-based local
installation.

