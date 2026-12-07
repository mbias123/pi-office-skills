#!/usr/bin/env bash
# Build every example and exercise the editing commands. Needs LibreOffice, python-docx, python-pptx.
set -euo pipefail
here=$(cd "$(dirname "$0")/.." && pwd)
S="$here/skills"
out=$(mktemp -d)
trap 'rm -rf "$out"' EXIT
step() { printf '\n== %s\n' "$*"; }

step "libreoffice-docs: example -> docx, odt, pdf"
for ext in docx odt pdf; do python3 "$S/libreoffice-docs/mkdoc.py" "$S/libreoffice-docs/example.md" --out "$out/doc.$ext"; done

step "presentations: example, plain and with an accent"
python3 "$S/presentations/mkdeck.py" "$S/presentations/example.md" --out "$out/deck.pptx"
sed '0,/^---$/s//---\naccent: teal/' "$S/presentations/example.md" > "$out/teal.md"
python3 "$S/presentations/mkdeck.py" "$out/teal.md" --out "$out/teal.pdf"

step "office-edit: make a template, build into it, then edit"
python3 - "$out/template.docx" <<'PY'
import sys, docx
d = docx.Document()
d.sections[0].header.paragraphs[0].text = "Example Org · 1 Main Street"
d.add_paragraph("Sample body text that the build replaces.")
d.save(sys.argv[1])
PY
python3 "$S/office-edit/docedit.py" build --template "$out/template.docx" --md "$S/libreoffice-docs/example.md" --out "$out/built.docx"
python3 "$S/office-edit/docedit.py" replace "$out/built.docx" --find "Maya" --with "Mia" --all
python3 "$S/office-edit/docedit.py" format "$out/built.docx" --match "Annual Goals" --color red
python3 "$S/office-edit/docedit.py" inspect "$out/built.docx" | head -5

printf '\nall smoke tests passed\n'
