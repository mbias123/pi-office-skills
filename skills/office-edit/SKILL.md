---
name: office-edit
description: >
  Build a new document inside a template or letterhead from ~/Documents/Templates (organization letterhead, report or form templates), or change an existing Word or LibreOffice document (.docx, .odt, .doc) in place: fill in a template or form, replace names and dates, fill or add table rows, restyle headings or fonts, bold or colour text, add or delete paragraphs, change margins or orientation. Uses docedit.py (python-docx), keeping the document's own formatting, with a backup of every version. Use when the user gives a path to a document that already exists, or says edit, update, fill in, fix, change, template, form, mail merge, letterhead. Triggers: letterhead, template, on our letterhead, official, edit document, existing docx, fill template, fill form, update the file, change the font in, replace text in.
---

# Editing existing documents

`docedit.py` (beside this file) changes a document that already exists while keeping its own formatting. `SKILL_DIR` is the directory you read this file from (for pi, usually `~/.pi/agent/skills/office-edit`).

## First: was this document made from Markdown?

Before anything else, check for a `.md` file with the same name beside the document:
```bash
ls "${FILE%.*}.md"
```
If it exists, the document was made by the **libreoffice-docs** skill. **Stop using this skill**: edit that `.md` and rebuild with mkdoc.py as libreoffice-docs explains (its style table covers colours, fonts, sizes and columns). That is far easier and better than editing the .docx.

Use this skill for everything else: templates, forms, letterhead, files people send. Slide decks (.pptx) belong to the **presentations** skill: a deck made there has a matching .md, so edit that and rebuild.

## Building a new document on a template or letterhead

When the user asks for a document "on our letterhead", "using the template", or "official":

1. `ls ~/Documents/Templates/` and, if it exists, read `~/Documents/Templates/BRAND.md` (brand colours, logos, which template is which). Pick the template by name. If none fits, tell the user what's there.
2. Run `date +"%B %-d, %Y"` and use that for today's date and the current year. Never guess dates or years.
   Write the content as Markdown in `~/Documents/<Short-Name>.md`. Use the same Markdown as the libreoffice-docs skill: `##` headings, lists, tables with `{widths=…}`, `> [!NOTE]` callouts, ` ```info `, ` ```stats `, ` ```signatures `, `{color=… .bold}` attributes. A `title:`/`subtitle:`/`meta:` front matter makes a title at the top. Leave out `theme`, `font` and `banner`: the template decides the look.
3. Build it (the template is never changed):
   ```bash
   python3 SKILL_DIR/docedit.py build --template ~/Documents/Templates/<Template>.docx --md ~/Documents/<Short-Name>.md --out ~/Documents/<Short-Name>.docx --preview
   ```
   It keeps the template's logo, header, footer, margins and font, and colours headings and tables with the template's brand colour (`--accent "#hex"` to override). If the template has a `{{body}}` line, the content goes there; otherwise it replaces the template's sample text.
4. Look at the preview pages, fix the .md and rebuild if needed. To change it later, edit the .md and build again.

Tables: the options go on their own line straight after the table, numbers separated by commas, one per column:
```
| Module | Topic | Length |
|---|---|---|
| Phishing | Spotting scams | 30 min |
{widths=3,3,1}
```

For a plain letter, skip the title front matter and write the date, address block, salutation, body paragraphs and closing as ordinary paragraphs. End with a normal closing, not a signatures block:
```
Sincerely,
<br><br><br>
**Full Name**<br>
Job Title
```
Use ` ```signatures ` only for forms that need signing and dating. It makes one signature line **per line**, so write one signer per line (`Parent/Guardian`), never a name and a title on separate lines.

## Never

- Never unzip the .docx or edit its XML by hand, and never use UNO or `soffice --accept`.
- Never `pip install` anything. If `docedit` says python-docx is missing, tell the user to install it (Arch: `sudo pacman -S python-docx`; elsewhere: `pip install --user python-docx`).
- Never retype a document from scratch to change a few things. Edit it.

## Steps

1. **Inspect first, always:**
   ```bash
   python3 SKILL_DIR/docedit.py inspect /path/to/file.docx
   ```
   It prints numbered paragraphs (`P12 [Heading 1] text…`), tables (`T0` with rows `r0`, `r1`…), the header and footer, any PLACEHOLDERS it found (`{{name}}`, `[Student Name]`, `_____`) and the styles in use. Paragraph and table numbers in every command come from here. Add `--full` to see complete text and every table row.

2. **Make the changes** with the commands below. Each one saves over the file and prints `backup:` (the previous version, kept in `~/.cache/docedit/backups/`). To keep the original untouched, add `--out /path/new-name.docx` to the first command and edit that new file afterwards.

3. **Check:** run `inspect` again to confirm the text, then `preview` and look at page 1 with the read tool:
   ```bash
   python3 SKILL_DIR/docedit.py preview /path/to/file.docx
   ```

4. **Tell the user** what changed, the file path, and where the backup is.

## Commands

| To | Run |
|---|---|
| replace text (first match) | `docedit.py replace FILE --find "old" --with "new"` (add `--all` for every match) |
| fill a template | write `values.json` as `{"{{name}}": "Maya", "[Date]": "May 4, 2026"}`, then `docedit.py replace FILE --json values.json` |
| change one table cell | `docedit.py set-cell FILE --table 0 --row 1 --col 2 --text "new"` |
| add rows to a table | write rows.csv (no header line), then `docedit.py fill-table FILE --table 0 --csv rows.csv` (fills empty rows, then adds rows) |
| bold / colour / highlight words | `docedit.py format FILE --match "exact words" --bold --color red --highlight yellow` |
| format whole paragraphs | `docedit.py format FILE --para 12-14 --size 12 --align center` (also `--italic --underline --font "Arial" --style "Heading 2"`) |
| restyle all headings / body text | `docedit.py style FILE --name "Heading 1" --color navy --size 16 --font "Arial" --apply-runs` |
| add a paragraph | `docedit.py insert FILE --after 12 --text "New text" [--style "List Bullet"]` (`--before 0` = top of the document) |
| delete paragraphs | `docedit.py delete FILE --para 12-14` |
| margins / orientation / paper | `docedit.py page FILE --margins 1 --orientation landscape --paper letter` |
| PDF copy | add `--out FILE.pdf` to any change command |

Notes:
- `--match` and `--find` need the exact text, case included. If it says "not found", run `inspect --full` and copy the words exactly.
- For "change the font of the whole document", restyle `Normal` with `--apply-runs` (body text), then each heading style.
- Paragraph numbers change after `insert` and `delete`. Run `inspect` again before using numbers.
- Colours: hex `#1F3A68` or red orange amber yellow green teal blue navy purple pink brown gray black crimson. Highlights: yellow green blue pink red gray.
- .odt and .doc files work the same way: they're converted through .docx and back automatically.

## Anything the commands can't do

Write a short python-docx script with the write tool and run it with `python3`. Only use these known-good calls:

```python
import docx
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
d = docx.Document("/path/file.docx")
p = d.paragraphs[3]                      # body paragraphs (same order as inspect's P numbers when there are no tables before it)
p.text                                   # read text
r = p.add_run(" more text"); r.bold = True; r.font.size = Pt(11); r.font.color.rgb = RGBColor.from_string("1F3A68")
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.style = d.styles["Heading 2"]
t = d.tables[0]; t.cell(1, 2).text = "x"   # row 1, column 2
row = t.add_row(); row.cells[0].text = "new"
d.add_paragraph("At the end", style="List Bullet")
d.add_page_break()
d.add_picture("/path/logo.png", width=Inches(1.5))
s = d.sections[0]; s.left_margin = Inches(1); s.header.paragraphs[0].text = "Header text"
d.save("/path/file.docx")
```

Setting `.text` on a paragraph or cell wipes its run formatting. To keep formatting, prefer `docedit.py replace`.
