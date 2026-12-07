# pi office skills

Agent skills for making **Word / LibreOffice documents and PowerPoint / Impress slide decks** from a chat with an AI agent. They were built for, and tested with, a **small local model** running in [pi](https://github.com/earendil-works/pi) on [Omarchy](https://omarchy.org). Any harness that reads `SKILL.md` folders can use them.

![A two-page document made from Markdown](docs/document.png)

![A slide deck in the plain design](docs/deck-plain.png)

## Why

Ask a small local model to "make a report in LibreOffice" and it usually reaches for UNO or python-docx. It then guesses API names, crashes, retries and gives up. These skills take that guessing away:

- **The model writes Markdown.** That's something even a small model is good at.
- **One script does the rest.** It handles the styling and the LibreOffice conversion, so there's nothing for the model to get wrong.
- **The model checks its own work.** Every build can render page or slide images (`--preview`), so a model that accepts images can look at the result and fix problems.
- **The skill files are prescriptive.** Each one gives exact syntax, a complete example and a short "never do this" list. Small models follow examples much better than descriptions.

With a 35B mixture-of-experts model (3B active parameters) on an 8 GB GPU, typical requests finish in 1–2 minutes with no failed tool calls:
- a 3-page report
- a letter on an organization's letterhead
- an 11-slide deck with speaker notes
- "make the headings red and add a table of contents"

## The skills

| Skill | What it does | Script |
|---|---|---|
| **libreoffice-docs** | New documents from Markdown: title banner, themes, tables, callouts, info grids, big-number rows, signature lines, table of contents, columns, header and footer, page numbers. Output .docx, .odt or .pdf. | `mkdoc.py` (standard-library Python only) |
| **office-edit** | Edits existing .docx, .odt or .doc files in place, keeping their formatting: inspect, replace and fill placeholders, fill tables, format, restyle, insert and delete paragraphs, and page setup, with a backup of every version. Also builds a new document *inside* a template or letterhead. | `docedit.py` + `mdbuild.py` (python-docx) |
| **presentations** | Slide decks from Markdown: title and section slides, bullets, two or three columns, picture slides, tables, big-number slides and speaker notes. The default is a built-in plain design, with an optional accent colour and font; it can also use your own .pptx template. Output .pptx, .odp or .pdf. | `mkdeck.py` (python-pptx) |

The skills hand off to each other. A document made by libreoffice-docs has a matching `.md`, so office-edit sends edits back to that file instead of patching the .docx. A slide request that lands in a document skill is passed to presentations.

## Install

Requirements: Python 3, LibreOffice, poppler (`pdftoppm`, for previews), python-docx, python-pptx.

```bash
# Arch / Omarchy
sudo pacman -S --needed libreoffice-fresh poppler python-docx
yay -S python-pptx

# elsewhere: install LibreOffice and poppler with your package manager, then
pip install --user python-docx python-pptx
```

Then link the skills into your agent's skills folder:

```bash
git clone https://github.com/mbias123/pi-office-skills ~/Projects/pi-office-skills
cd ~/Projects/pi-office-skills
./install.sh                    # pi: ~/.pi/agent/skills
./install.sh ~/.claude/skills   # or any other harness's skills folder
```

`install.sh` symlinks the three folders, so a `git pull` updates them. It never overwrites an existing folder with the same name, and it lists anything that's still missing.

Run `test/smoke.sh` to build every example and try out the editing commands.

## Using it

Just ask your agent:

- *"Write a one-page memo to staff about the new printer policy, as a Word document."*
- *"Make the headings navy, use Arial and add a table of contents."*
- *"Put this on our letterhead"* (with a template in `~/Documents/Templates`)
- *"Fill in the student name and date in ~/Downloads/permission-form.docx."*
- *"Make an 8-slide deck for the board on our device refresh, teal, with speaker notes."*

The model writes `~/Documents/<Name>.md`, builds `~/Documents/<Name>.docx` or `.pptx`, looks at the preview, and tells you the path. To change something later, just ask: it edits the `.md` and rebuilds. Add "open it" to have the result opened in LibreOffice. On Omarchy/Hyprland it opens on an empty workspace.

You can also run the scripts yourself:

```bash
python3 skills/libreoffice-docs/mkdoc.py report.md --out report.docx --preview
python3 skills/presentations/mkdeck.py talk.md --out talk.pptx --preview
python3 skills/office-edit/docedit.py inspect letter.docx
python3 skills/office-edit/docedit.py build --template letterhead.docx --md letter.md --out letter.docx
```

Each script prints its full format with `--syntax` (mkdoc, mkdeck) or `--help`.

### What the Markdown looks like

A document (see [`skills/libreoffice-docs/example.md`](skills/libreoffice-docs/example.md) for a full one):

````markdown
---
title: Device Refresh Plan
subtitle: 2027–2028 School Year
meta: December 7, 2026 · Technology Office
theme: navy
toc: yes
---

```info
Owner: Jordan Lee
Budget: $310,000
```

## Timeline {color=teal}

| Phase | Dates | Devices |
|---|---|---:|
| Pilot | Jan–Feb | 120 |
| Rollout | Mar–Jun | 3,980 |
{widths=2,2,1 zebra=no}

> [!WARNING] Order deadline
> Purchase orders must be in by **January 15**.
````

A deck (see [`skills/presentations/example.md`](skills/presentations/example.md)):

````markdown
---
accent: teal
footer: Board Meeting
---

# Device Refresh
Recommendation for 2027–2028

---

## The fleet is aging out
- 40% of Chromebooks reach end of support in June
- Repair costs doubled since 2024
Notes: Lead with the support date, not the cost.

---

## Before and after
### Today
- 5-year-old devices
+++
### After
- New devices, 3-year warranty
````

![The same deck with accent: teal and a serif font](docs/deck-accent.png)

## Templates and branding

Nothing is branded by default. Documents and decks use the built-in designs unless the user asks for a template.

Put your organization's files in `~/Documents/Templates/` (or set `OFFICE_TEMPLATES`):

- **Letterhead or report templates (.docx, .dotx, .odt):** `docedit.py build --template` writes the content into the template. It keeps the logo, header, footer, margins and fonts, and picks up the template's brand colour for headings and tables. If the template contains a `{{body}}` line, the content goes there; otherwise the template's sample text is replaced. The template file itself is never changed.
- **Slide templates (.pptx, .potx):** in a deck, `template: acme` matches any template whose file name contains "acme"; a full path also works. mkdeck uses the template's own layouts, and works out which layout is which from its placeholders. To control that yourself, add a `<template>.profile.json` beside it:

  ```json
  {
    "layouts": {
      "title": "Title Slide",
      "title-photo": "Custom Layout",
      "section": {"light": "Section Header", "dark": "Section Dark"},
      "content": {"light": "Title and Content", "dark": "Content Dark"},
      "two-column": "Two Content",
      "picture": "Title Only",
      "blank": "Blank"
    },
    "dark_layouts": ["Section Dark", "Content Dark"],
    "colors": {"primary": "#1F3A68", "accent": "#2E75B6", "highlight": "#9DC3E6"}
  }
  ```

  Keys are the names used after `layout:` in a slide. Values are layout names inside the .pptx; run `mkdeck.py --layouts --template <file>` to list them.
- **`BRAND.md` (optional):** a short note on your colours, logo files and which template is for what. The skills read it when the user mentions the brand.

## How it works

- **mkdoc.py** writes a Flat ODF (`.fodt`) document with real paragraph styles, then has headless LibreOffice convert it. It uses its own LibreOffice profile, so it never collides with a LibreOffice window you have open. It works around a few Word quirks: Word merges tables that touch and drops cell padding.
- **mdbuild.py** renders the same Markdown straight into python-docx, so it can go inside an existing template.
- **mkdeck.py** puts slides into the template's own layout placeholders. It does three things that python-pptx doesn't do on its own:
  - copies footer and slide-number placeholders onto each slide
  - shrinks text to fit and warns when a slide has too much
  - keeps the slide XML in the order PowerPoint requires, so the file opens without a repair prompt

  The plain design is python-pptx's built-in template, widened to 16:9 and recoloured.
- **Previews:** LibreOffice renders a PDF, which `pdftoppm` turns into page images. Decks also get a single overview image of every slide.

## Limits

- **No generated images:** the models these skills target can't draw. Picture slides use photos the user supplies, or ones already on disk.
- **No charts yet.** A ` ```chart ` block, rendered with matplotlib, would be the obvious next feature.
- **Not every document feature:** tracked changes, comments, footnotes and form fields aren't supported. office-edit has a python-docx cheat sheet for one-off changes the commands don't cover.
- **Tested setup:** tested mostly on Arch/Omarchy with LibreOffice 26.x and one local model. Hosted models also work fine, but they already have capable document skills of their own. The main value here is for small, local models.

## License

MIT. See [LICENSE](LICENSE).
