# Codex Adapter

## Install

Personal install:

```bash
git clone https://github.com/ckdfs/group-meeting-pptx.git ~/.codex/skills/group-meeting-pptx
```

Or, from an existing checkout:

```bash
./install.sh codex
```

## Invoke

Use an explicit skill mention:

```text
Use $group-meeting-pptx to build a group meeting PPT from my notes and figures.
```

Natural-language prompts such as "帮我做组会汇报 PPT" should also trigger the
skill when it is installed and indexed.

## Notes

- `agents/openai.yaml` contains display metadata for OpenAI/Codex-style skill
  browsers.
- Keep build artifacts in the user's project or working directory, not inside
  the installed skill directory.
- If a bundled script path is needed, resolve it relative to the skill directory.

