#!/usr/bin/env bash
# Link these skills into an agent's skills folder.
#   ./install.sh                      -> ~/.pi/agent/skills (pi)
#   ./install.sh ~/.claude/skills     -> any other harness that reads SKILL.md folders
# Existing folders with the same name are left alone.
set -euo pipefail

here=$(cd "$(dirname "$0")" && pwd)
dest=${1:-$HOME/.pi/agent/skills}
mkdir -p "$dest"

for src in "$here"/skills/*/; do
  src=${src%/}
  name=$(basename "$src")
  target="$dest/$name"
  if [[ -L $target ]]; then
    ln -sfn "$src" "$target"
    echo "updated  $target"
  elif [[ -e $target ]]; then
    echo "skipped  $target (already exists; move it away to install this one)"
  else
    ln -s "$src" "$target"
    echo "linked   $target"
  fi
done

missing=()
command -v soffice >/dev/null || missing+=("LibreOffice (soffice)")
command -v pdftoppm >/dev/null || missing+=("poppler (pdftoppm, for --preview)")
python3 -c "import docx" 2>/dev/null || missing+=("python-docx (office-edit)")
python3 -c "import pptx" 2>/dev/null || missing+=("python-pptx (presentations)")
if ((${#missing[@]})); then
  echo
  echo "Still needed:"
  printf '  - %s\n' "${missing[@]}"
  echo "On Arch/Omarchy: sudo pacman -S --needed libreoffice-fresh poppler python-docx && yay -S python-pptx"
fi
