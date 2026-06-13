#!/usr/bin/env bash
set -euo pipefail

SKILL_NAME="group-meeting-pptx"
REPO_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"

usage() {
  cat <<'USAGE'
Usage:
  ./install.sh claude
  ./install.sh codex
  ./install.sh copilot
  ./install.sh agents
  ./install.sh project-claude /path/to/project
  ./install.sh project-agents /path/to/project

Installs this checkout as a symlinked Agent Skill. Existing real directories are
left untouched; remove or rename them first if you want to replace them.
USAGE
}

link_skill() {
  local target_dir="$1"
  local target="${target_dir}/${SKILL_NAME}"

  mkdir -p "$target_dir"

  if [[ -L "$target" ]]; then
    ln -sfn "$REPO_DIR" "$target"
    echo "Updated symlink: $target -> $REPO_DIR"
    return
  fi

  if [[ -e "$target" ]]; then
    echo "Refusing to overwrite existing non-symlink path: $target" >&2
    echo "Move it aside, then rerun this installer." >&2
    exit 1
  fi

  ln -s "$REPO_DIR" "$target"
  echo "Installed: $target -> $REPO_DIR"
}

if [[ $# -lt 1 ]]; then
  usage
  exit 2
fi

case "$1" in
  claude)
    link_skill "$HOME/.claude/skills"
    ;;
  codex)
    link_skill "$HOME/.codex/skills"
    ;;
  copilot)
    link_skill "$HOME/.copilot/skills"
    ;;
  agents)
    link_skill "$HOME/.agents/skills"
    ;;
  project-claude)
    [[ $# -eq 2 ]] || { usage; exit 2; }
    link_skill "$(cd "$2" && pwd)/.claude/skills"
    ;;
  project-agents)
    [[ $# -eq 2 ]] || { usage; exit 2; }
    link_skill "$(cd "$2" && pwd)/.agents/skills"
    ;;
  -h|--help|help)
    usage
    ;;
  *)
    echo "Unknown target: $1" >&2
    usage
    exit 2
    ;;
esac

