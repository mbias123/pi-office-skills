---
name: libreoffice-docs
description: >
  Create polished, professional documents (Word / LibreOffice Writer / PDF) by writing Markdown and running one script, mkdoc.py, which handles all styling and LibreOffice conversion. Use for any request to make, write, draft or design a document, report, letter, memo, handout, form, IEP, lesson plan, policy, proposal, agenda, minutes, flyer or checklist in LibreOffice, OfficeLibre, Writer, Word, .docx, .odt or PDF. Triggers: LibreOffice, OfficeLibre, office, Writer, Word document, docx, odt, PDF, document, report, memo, letter, IEP.
---

# Making documents in LibreOffice

You write the content as Markdown. `mkdoc.py` (beside this file) turns it into a styled document: title banner, coloured headings, striped tables, info grids, callout boxes, big-number stats, signature lines, header, footer and page numbers. You do not style anything yourself.

`SKILL_DIR` below is the directory you read this file from (for pi, usually `~/.pi/agent/skills/libreoffice-docs`).

## Never

- **Never use UNO, `import uno`, python-docx, odfpy or macros.** Never start `soffice --accept=...`. Guessing those APIs is what made earlier attempts fail again and again. mkdoc.py already works.
- Never `pip install` anything and never install packages. mkdoc.py needs only Python and LibreOffice.
- Never `pkill -f soffice` (it kills your own shell). mkdoc.py uses its own LibreOffice profile, so an open LibreOffice window never gets in the way and there is nothing to kill.
- Never edit the .odt/.docx of a document made here: edit its .md and run mkdoc.py again.

## Steps

1. **Plan in one line each:** who reads it, the sections, and the output type (`.docx` if it will be shared with Word users or emailed; `.odt` for LibreOffice; `.pdf` for a final read-only copy). If the user didn't say, use `.docx`.

2. **Check today's date** with `date +"%B %-d, %Y"` when the document has a date or year in it. Never guess.
   **Write the Markdown** to `~/Documents/<Short-Name>.md` with the write tool. Start from `SKILL_DIR/example.md` (a complete, good-looking IEP: read it first and copy its shape). Run `python3 SKILL_DIR/mkdoc.py --syntax` if you need the full list of what's supported.

3. **Build it with a preview:**
   ```bash
   python3 SKILL_DIR/mkdoc.py ~/Documents/<Short-Name>.md --out ~/Documents/<Short-Name>.docx --preview
   ```
   It prints `saved:`, then a `preview:` PNG path for each page, then any `warning:` lines. Fix every warning.

4. **Look at the page images** with the read tool (at least page 1 and the last page). Check: nothing cut off, no near-empty last page, tables readable, no leftover Markdown symbols like `**` or `|`. If something is wrong, edit the .md and run step 3 again.

5. **Open it** when the user wants to see it (or asked to launch it): run step 3's command again with `--open` instead of `--preview`. That switches to an empty workspace and opens the document in LibreOffice.

6. **Tell the user** the file path, and that they can ask for changes. Keep the .md: it is the source for every later edit.

## What you can write

Run `python3 SKILL_DIR/mkdoc.py --syntax` for the full reference. The essentials:

```
---
title: Document Title          (coloured banner at the top of page 1)
subtitle: One line under it
meta: Date · Organisation · Author
header: Organisation name      (top-left of every page; the title goes top-right)
footer: CONFIDENTIAL           (bottom-left of every page; "Page X of Y" is added)
theme: teal                    teal | navy | plum | forest | slate | crimson | amber
---
```

- `## Section`, `### Subsection`. Use `##` for sections, since the banner is already the title.
- Paragraphs, `**bold**`, `*italic*`, `~~strike~~`, `==highlight==`, `[link](https://…)`, `- bullets`, `1. numbers`, `- [ ] checkbox`, `- [x] checked`
- Pipe tables (first row = header). Number columns right-align on their own.
- `> [!NOTE] Title` then `> text` lines: a callout box. Also `[!TIP]`, `[!WARNING]`, `[!IMPORTANT]`.
- ` ```info ` block of `Key: Value` lines: a shaded detail grid (names, dates, IDs).
- ` ```stats ` block of `Label: Value` lines (2–5): a row of big numbers.
- ` ```signatures ` block: one signature + date line **per line**, so write each signer on one line (`Case Manager — Dr. Elena Vasquez`). Letters end with a normal "Sincerely," closing instead.
- `---` divider, `\newpage` page break, `![Caption](/absolute/path.png){width=60%}` image.

## Changing the look when the user asks

Change the .md and rebuild. Find the request in this table and write exactly what it says:

| User asks for | Write |
|---|---|
| our colour / brand colour #003366 / "make it blue" | front matter `accent: #003366` (or `accent: blue`) |
| a different font / "use Arial" / "Times" | `body_font: Arial` and/or `heading_font: Arial` (Arial → Liberation Sans on screen, real Arial in Word) |
| bigger / smaller text | `font_size: 12` (default 10.5; everything scales) |
| double spacing / more space between lines | `line_spacing: 2` (or 1.5) |
| justified text | `align: justify` |
| wider / narrower margins | `margins: 1` (inches) |
| more formal / plainer title, no coloured block | `banner: minimal` (or `banner: no`) |
| our logo in the header | `logo: /absolute/path/logo.png` |
| a table of contents | `toc: yes` |
| no page numbers | `page_numbers: no` |
| landscape / A4 | `orientation: landscape` / `paper: a4` |
| make this heading red | `## Heading text {color=red}` |
| centre this line / make it bigger | add ` {.center size=14}` at the end of the paragraph |
| make this sentence stand out | ` {.bold bg=yellow}` at the end of the paragraph, or `==words==` |
| colour some words | `[these words]{color=red}`  (also `.bold`, `size=14`, `bg=yellow`) |
| table column widths | a line right after the table: `{widths=3,1,1}` (one number per column) |
| table header colour / no stripes / smaller | `{header=navy zebra=no size=9}` on that same line |
| highlight a row | add `{rowbg=red}` to any cell of that row |
| colour or bold one cell | `| text {bg=yellow .bold} |` |
| merge cells | `| text {span=2} | |` (the spanned cell after it stays empty) |
| two columns of text | `::: columns=2` on its own line before, `:::` after |

Colours: hex (`#1F3A68`) or a name: red orange amber yellow green teal blue navy purple pink brown gray black. As `bg=`, a name gives a soft shade.

If a request isn't in this table or `--syntax`, tell the user plainly that the generator can't do that, and offer the closest option. Don't invent syntax: unknown keys are printed as `warning:` lines.

**Brand and templates:** documents are plain by default: no organization logo, colours or letterhead unless the user asks for them. If the user mentions their organisation's brand, logo or colours, read `~/Documents/Templates/BRAND.md` if it exists and use its accent colour and logo path in the front matter. If they want it **on the letterhead** or **in a template**, use the **office-edit** skill's build command instead (same Markdown, the template supplies the look).

**Slides / presentations / PowerPoint**: use the **presentations** skill, not this one.

**Existing documents** that weren't made from a .md here (a template, a form, a file someone sent): use the **office-edit** skill instead.

## What makes it look great

- Open with the banner, then an ` ```info ` grid of the key facts, then (if there are numbers worth showing) a ` ```stats ` row.
- Short paragraphs (2–4 sentences). Put anything with columns of data in a table, not in prose.
- One callout per page at most, for the thing the reader must not miss.
- Pick a theme that suits the content: navy or slate for formal and technical documents, teal or forest for education and student work, crimson for urgent notices.
- Realistic, specific content: real-looking names, dates, numbers and measurable goals. For demo or sample documents, invent the data and say it's sample data in the `meta:` line.
- For signature or approval documents, end with ` ```signatures `.
- Keep it to what was asked. A one-page memo shouldn't grow to four pages.

## If something goes wrong

- `mkdoc: LibreOffice conversion ... failed`: run the same command again once. If it fails again, build `--out ~/Documents/<Short-Name>.fodt` (no LibreOffice needed) and show the user the error.
- Stray `**` or `|` in the preview: a Markdown typo (an unclosed `**`, or a table row missing its leading `|`). Fix the .md.
- A table looks cramped: shorten the cell text or use fewer columns; use `<br>` inside a cell for a line break.
