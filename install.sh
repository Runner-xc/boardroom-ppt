#!/usr/bin/env bash
set -euo pipefail

SKILL_NAME="boardroom-ppt"
REPO_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"

link_skill() {
  local target_root="$1"
  mkdir -p "$target_root"
  local link_path="$target_root/$SKILL_NAME"
  if [ -L "$link_path" ]; then
    rm "$link_path"
  elif [ -e "$link_path" ]; then
    echo "[skip] $link_path exists and is not a symlink. Back it up manually if you want to replace it."
    return
  fi
  ln -s "$REPO_DIR" "$link_path"
  echo "[ok] Linked $link_path -> $REPO_DIR"
}

echo "Installing $SKILL_NAME skill symlinks..."
link_skill "$HOME/.gemini/config/skills"
link_skill "$HOME/.agents/skills"

if [ -d "$HOME/.claude" ]; then
  link_skill "$HOME/.claude/skills"
fi

if [ -d "$HOME/.codex" ]; then
  link_skill "$HOME/.codex/skills"
fi

if [ -d "$HOME/.hermes" ]; then
  link_skill "$HOME/.hermes/skills"
fi

if [ -d "$HOME/.openclaw" ]; then
  link_skill "$HOME/.openclaw/skills"
fi

echo "Done. Any git pull or local update in $REPO_DIR takes effect immediately."
