#!/usr/bin/env bash
set -euo pipefail

SKILL_SRC="$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)"
SKILL_NAME="dremig-pptx"

TARGETS=(
  "${HOME}/.claude/skills/${SKILL_NAME}"
  "${HOME}/.codex/skills/${SKILL_NAME}"
  "${HOME}/.gemini/config/skills/${SKILL_NAME}"
)

for dst in "${TARGETS[@]}"; do
  mkdir -p "$(dirname "${dst}")"
  rm -rf "${dst}"
  ln -s "${SKILL_SRC}" "${dst}"
  echo "Linked: ${dst} -> ${SKILL_SRC}"
done
