---
name: presentations
description: >
  Make PowerPoint / LibreOffice Impress slide decks in a clean plain design, or on the user's own .pptx template when asked, by writing Markdown and running one script, mkdeck.py. Photo title slides, section dividers, bullets, two and three columns, picture slides, tables, big-number slides and speaker notes, all in the template's own design. Use for any request for a presentation, slides, slide deck, PowerPoint, pptx, Impress, keynote, talk, training session or board presentation. Triggers: presentation, slides, deck, PowerPoint, pptx, odp, Impress, slideshow.
---

# Making slide decks

You write the slides as Markdown. `mkdeck.py` (beside this file) puts them into the template's own layouts: logo, colours, fonts and backgrounds come from the template. `SKILL_DIR` is the directory you read this file from (for pi, usually `~/.pi/agent/skills/presentations`). The default is a built-in plain design; a .pptx template is used only on request.

## Never

- Never write python-pptx code, UNO or macros, and never unzip the .pptx. mkdeck.py already handles all of it.
- Never `pip install` anything. If mkdeck says python-pptx is missing, tell the user to install it (Arch: `yay -S python-pptx`; elsewhere: `pip install --user python-pptx`).
- Never `pkill -f soffice`.

## Steps

1. **Plan the deck:** who it's for, how long the talk is (about 1 slide per minute), and the 3–5 sections. If the user didn't say, aim for 8–12 slides. Run `date +"%B %-d, %Y"` if the deck mentions a date or year.
2. **Write the Markdown** to `~/Documents/<Short-Name>.md`, copying the shape of `SKILL_DIR/example.md` (read it first).
3. **Build with a preview:**
   ```bash
   python3 SKILL_DIR/mkdeck.py ~/Documents/<Short-Name>.md --out ~/Documents/<Short-Name>.pptx --preview
   ```
   It prints `saved:`, then `overview:` (one image with every slide), the per-slide `preview:` images, and any `warning:` lines.
4. **Look at the overview image** with the read tool. Check that no slide is crowded, there's no tiny text, and no slide is empty. Fix every `warning:` (usually "too much text": split that slide into two). Edit the .md and build again.
5. **Open it** if the user wants to see it: the same command with `--open` instead of `--preview`.
6. Tell the user the path and that the .md is the source for changes. `.odp` or `.pdf` work as `--out` too.

## Plain or a template

- **Default is plain:** leave out the `template:` line. Clean white slides with coloured title and section slides. Add `accent: <colour>` (navy, blue, teal, green, red, purple, orange, gray or `#hex`) and `font: <name>` (e.g. `Liberation Serif`) if the user asks for a colour or font.
- **A template only when the user asks** for one ("our template", "branded", "the Acme template"): `ls ~/Documents/Templates/*.pptx`, then add `template: <part of its file name>` (or a full path). If `~/Documents/Templates/BRAND.md` exists, read it first. Run `python3 SKILL_DIR/mkdeck.py --layouts --template <name>` to see the layout names that template offers.
- Don't add an organization's name, footer or photos unless the user asked for them.

## The format

~~~
---
accent: teal                          (optional colour; plain decks)
footer: Spring Staff Meeting          (small text on content slides; optional)
template: acme                        (ONLY if the user asked for a template)
style: light                          light = white content slides, dark = dark background
---

# Deck Title
Subtitle line

---

# Section Name
(a slide with only a # heading = section divider)

---

## Slide Title
- Short point
  - Sub-point (two spaces)
- Another point with **bold** or [green words]{color=green}
Notes: What the presenter says. Can run over several lines.

---

## Two Columns
### Left heading
- point
+++
### Right heading
- point

---

## Picture Slide
![](/absolute/path/photo.jpg)
- One or two points beside the photo

---

## Table Slide
| Item | Cost |
|---|---:|
| Devices | $310,000 |

---

## By the Numbers
```stats
Devices: 4,100
Uptime: 99.9%
```
~~~

Slides are separated by a line with only `---`. The layout is picked from the content: first `#` = photo title slide, a lone `#` = section, `+++` = columns (two `+++` = three columns), an image = picture slide, a table or `stats` = drawn on a content slide.

To choose yourself, put `layout: <name>` on its own line in the slide: `title`, `section`, `content`, `two-column`, `three-column`, `picture`, `blank` (a template can add more: see `--layouts`). Put `style: dark` in one slide to make just that slide dark.

## What makes a good deck

- **One idea per slide.** 3–5 bullets, each under about 10 words. Put the detail in `Notes:`, not on the slide.
- Titles say the point: "MFA cut account takeovers by 80%" beats "MFA results".
- Use a section slide between major parts, and a `stats` slide for the 2–4 numbers people should remember.
- Mix it up: columns for comparisons (before/after, this month/next month), a table only for 3–6 rows, a picture slide when there's a relevant photo.
- End with a clear ask or next steps, then a `# Questions?` slide (a lone `#` heading makes it a centred section slide).
- Photos: only ones the user gave you or that exist on disk (`ls ~/Documents/Templates/photos/ ~/Pictures/`). Never invent image paths; no photo is better than a broken one.
