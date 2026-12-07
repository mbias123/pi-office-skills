#!/usr/bin/env python3
"""mkdeck: build a PowerPoint deck from Markdown, using a .pptx template's own layouts.

    python3 mkdeck.py deck.md --out ~/Documents/Name.pptx [--preview] [--open]

Output: .pptx (or .odp / .pdf, converted by LibreOffice). Run --syntax for the format.
Default: a plain built-in design. Use a .pptx template with  template: <name or path>
"""
import argparse, copy, glob, json, math, os, re, shutil, subprocess, sys, tempfile, time

try:
    from pptx import Presentation
    from pptx.dml.color import RGBColor
    from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
    from pptx.oxml.ns import qn
    from pptx.util import Emu, Pt, Inches
except ImportError:
    sys.exit("mkdeck: python-pptx is not installed. Install it (Arch: yay -S python-pptx; elsewhere: pip install --user python-pptx)")

TEMPLATE_DIR = os.path.expanduser(os.environ.get("OFFICE_TEMPLATES", "~/Documents/Templates"))
DEFAULT_TEMPLATE = "plain"
IMAGE_DIRS = [os.path.dirname(os.path.abspath(__file__))]  # relative image paths: the .md's folder, then here


def find_template(name):
    """'plain', a path, or a short name matched against the .pptx files in TEMPLATE_DIR."""
    n = str(name).strip()
    if n.lower() in PLAIN_NAMES or os.path.exists(os.path.expanduser(n)):
        return n
    for f in sorted(glob.glob(os.path.join(TEMPLATE_DIR, "*.pptx")) + glob.glob(os.path.join(TEMPLATE_DIR, "*.potx"))):
        if n.lower() in os.path.basename(f).lower():
            return f
    return n


def find_image(p):
    p = os.path.expanduser(p)
    if os.path.isabs(p):
        return p
    for d in IMAGE_DIRS:
        if os.path.exists(os.path.join(d, p)):
            return os.path.join(d, p)
    return p
PROFILE = os.path.join(tempfile.gettempdir(), f"mkdoc-lo-profile-{os.getuid()}")

SYNTAX = r"""
A deck is Markdown. Slides are separated by a line with only ---.

FRONT MATTER (optional, first lines, between --- lines):
  ---
  (no template line)      plain built-in design: white slides, coloured title and section slides
  template: acme          a .pptx in ~/Documents/Templates whose name contains "acme"
  template: /path/x.pptx  any other .pptx template
  accent: teal            plain only: main colour (name or #hex)
  font: Liberation Sans   plain only: font for the whole deck
  footer: Spring Staff Meeting         (small text at the bottom of content slides)
  style: light            light (white content slides) | dark (dark content slides)
  slide_numbers: yes
  ---

SLIDES (the layout is chosen for you):
  # Big Title              first slide with a # heading = title slide (photo)
  Subtitle line            the line under it is the subtitle

  # Section Name           a slide with only a # heading (later in the deck) = section divider
  Optional subtitle

  ## Slide Title           ## heading + bullets = content slide
  - Bullet point
    - Sub-point (indent 2 spaces)
  Plain line without a dash = paragraph without a bullet
  **bold**, *italic*, [link](https://…), [words]{color=green}

  ## Two Things            columns: separate them with a line containing only +++
  ### Left heading         (optional bold column heading)
  - point
  +++
  ### Right heading
  - point                  (3 columns = two +++ lines)

  ## Picture Slide         an image makes a picture slide (photo fills the left side)
  ![](/absolute/path/photo.jpg)
  - points beside it

  ## Budget                a pipe table is drawn as a styled table
  | Item | Cost |
  |---|---:|
  | Devices | $310,000 |

  ## By the numbers        big numbers (2-4)
  ```stats
  Devices deployed: 4,100
  Uptime: 99.9%
  ```

PER-SLIDE OPTIONS (own line anywhere in the slide):
  layout: section-green    choose a layout yourself (names below)
  style: dark              dark version of this one slide
  Notes: what the presenter says (speaker notes; may continue on following lines)

LAYOUT NAMES: title  section  content  two-column  three-column  picture  blank
  (a template's .profile.json can add its own, e.g. title-photo or section-green: run --layouts)
"""


def die(msg):
    sys.exit(f"mkdeck: {msg}")


WARN = []


def hexrgb(h):
    return RGBColor.from_string(h.lstrip("#").upper())


COLOR_NAMES = {"red": "#B3261E", "orange": "#C25E00", "green": "#5D9732", "lime": "#C1D82F", "navy": "#071D49",
               "blue": "#1F5FAD", "teal": "#1F6E6B", "purple": "#6B2F6B", "gray": "#666666", "grey": "#666666",
               "white": "#FFFFFF", "black": "#1A1A1A", "yellow": "#C1D82F", "amber": "#A65E00"}


def color(v):
    v = v.strip().lower()
    if v in COLOR_NAMES:
        return COLOR_NAMES[v]
    if re.fullmatch(r"#?[0-9a-f]{6}", v):
        return "#" + v.lstrip("#").upper()
    WARN.append(f"unknown colour '{v}'")
    return None


# ---------------------------------------------------------------- template + profile
PLAIN_NAMES = ("plain", "none", "no", "default", "blank", "simple")
PLAIN_PROFILE = {"layouts": {
    "title": "Title Slide", "section": "Title Slide",
    "content": "Title and Content", "two-column": "Two Content", "three-column": "Two Content",
    "picture": "Title Only", "blank": "Blank"}}


def mix(h, other="#FFFFFF", t=0.6):
    a, b = hexrgb(h), hexrgb(other)
    return "#" + "".join(f"{round(x + (y - x) * t):02X}" for x, y in zip(a, b))


class Template:
    def __init__(self, path, accent=None, font=None):
        path = find_template(path)
        self.plain = str(path).strip().lower() in PLAIN_NAMES
        if self.plain:
            self.init_plain(accent, font)
            return
        self.path = os.path.abspath(os.path.expanduser(path))
        if not os.path.exists(self.path):
            die(f"template not found: {self.path}. Templates: {', '.join(glob.glob(os.path.join(TEMPLATE_DIR, '*.pptx')))}")
        work = tempfile.mkdtemp(prefix="mkdeck-")
        src = self.path
        if not src.lower().endswith(".pptx"):  # .potx/.odp/.ppt -> .pptx
            r = subprocess.run(["soffice", f"-env:UserInstallation=file://{PROFILE}", "--headless", "--convert-to", "pptx",
                                "--outdir", work, src], capture_output=True, text=True, timeout=180)
            src = os.path.join(work, os.path.splitext(os.path.basename(src))[0] + ".pptx")
            if not os.path.exists(src):
                die(f"could not convert template {self.path}: {r.stderr}")
        self.prs = Presentation(src)
        # remove the template's own sample slides
        lst = self.prs.slides._sldIdLst
        for sid in list(lst):
            self.prs.part.drop_rel(sid.rId)
            lst.remove(sid)
        self.layouts = {L.name: L for L in self.prs.slide_layouts}
        prof_path = os.path.splitext(self.path)[0] + ".profile.json"
        self.profile = json.load(open(prof_path)) if os.path.exists(prof_path) else self.guess_profile()
        self.dark = set(self.profile.get("dark_layouts", []))
        self.colors = {"primary": "#1F3A68", "accent": "#2E7D4F", "highlight": "#C1D82F",
                       "dark_text": "#FFFFFF", "light_text": "#1A1A1A", **self.profile.get("colors", {})}

    def init_plain(self, accent, font):
        """No template: python-pptx's blank design, widened to 16:9, with one accent colour."""
        self.path = "plain"
        self.font = font or "Calibri"
        prs = self.prs = Presentation()
        scale = 4 / 3  # 10in -> 13.333in wide
        prs.slide_width = Emu(int(prs.slide_width * scale))
        for part in [prs.slide_master] + list(prs.slide_layouts):
            for off in part._element.iter(qn("a:off")):
                off.set("x", str(int(int(off.get("x")) * scale)))
            for ext in part._element.iter(qn("a:ext")):
                if ext.get("cx"):
                    ext.set("cx", str(int(int(ext.get("cx")) * scale)))
        primary = color(accent) if accent else "#1F3A68"
        primary = primary or "#1F3A68"
        self.colors = {"primary": primary, "accent": primary if accent else "#2E75B6",
                       "highlight": mix(primary, "#FFFFFF", 0.6) if accent else "#9DC3E6",
                       "dark_text": "#FFFFFF", "light_text": "#1A1A1A"}
        theme = prs.slide_master.part.part_related_by(
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme")
        xml = theme._blob.decode("utf-8")
        xml = re.sub(r"(<a:dk2>).*?(</a:dk2>)", rf'\g<1><a:srgbClr val="{primary.lstrip("#")}"/>\g<2>', xml, count=1, flags=re.S)
        xml = re.sub(r"(<a:accent1>).*?(</a:accent1>)", rf'\g<1><a:srgbClr val="{self.colors["accent"].lstrip("#")}"/>\g<2>',
                     xml, count=1, flags=re.S)
        if font:
            xml = re.sub(r'(<a:(?:major|minor)Font>\s*<a:latin typeface=")[^"]*', rf"\g<1>{font}", xml)
        theme._blob = xml.encode("utf-8")
        # titles: left-aligned, in the accent colour (tx2 = dk2), except the centred title slide
        ts = prs.slide_master._element.find(".//" + qn("p:titleStyle"))
        lvl1 = ts.find(qn("a:lvl1pPr"))
        lvl1.set("algn", "l")
        lvl1.find(".//" + qn("a:schemeClr")).set("val", "tx2")
        lvl1.find(qn("a:defRPr")).set("b", "1")
        lvl1.find(qn("a:defRPr")).set("sz", "3600")
        for L in prs.slide_layouts:
            for ph in L.placeholders:
                if "CENTER_TITLE" in str(ph.placeholder_format.type):
                    lst = ph._element.txBody.find(qn("a:lstStyle"))
                    lst.append(lst.makeelement(qn("a:lvl1pPr"), {"algn": "ctr"}))
                    lst[-1].append(lst.makeelement(qn("a:defRPr"), {"sz": "4400"}))
        self.layouts = {L.name: L for L in prs.slide_layouts}
        self.profile = PLAIN_PROFILE
        self.dark = set()

    def make_dark(self, slide):
        """Plain design: navy background and white text on this slide."""
        slide.background.fill.solid()
        slide.background.fill.fore_color.rgb = hexrgb(self.colors["primary"])
        ovr = slide._element.find(qn("p:clrMapOvr"))
        for ch in list(ovr):
            ovr.remove(ch)
        ovr.append(ovr.makeelement(qn("a:overrideClrMapping"), {
            "bg1": "dk2", "tx1": "lt1", "bg2": "dk1", "tx2": "lt1", "accent1": "accent1", "accent2": "accent2",
            "accent3": "accent3", "accent4": "accent4", "accent5": "accent5", "accent6": "accent6",
            "hlink": "hlink", "folHlink": "folHlink"}))

    def guess_profile(self):
        """No profile file: classify layouts by their placeholders."""
        found = {}
        for L in self.prs.slide_layouts:
            types = [str(p.placeholder_format.type) for p in L.placeholders]
            bodies = sum("BODY" in t or "OBJECT" in t for t in types)
            has_title = any("TITLE" in t and "SUB" not in t for t in types)
            if any("CENTER_TITLE" in t for t in types):
                found.setdefault("title", L.name)
                found.setdefault("section", L.name)
            elif "PICTURE" in " ".join(types) and has_title:
                found.setdefault("picture", L.name)
            elif has_title and bodies == 1:
                found.setdefault("content", L.name)
            elif has_title and bodies == 2:
                found.setdefault("two-column", L.name)
            elif has_title and bodies == 3:
                found.setdefault("three-column", L.name)
            elif not types:
                found.setdefault("blank", L.name)
        found.setdefault("content", self.prs.slide_layouts[min(1, len(self.prs.slide_layouts) - 1)].name)
        return {"layouts": found}

    def layout(self, alias, style):
        spec = self.profile["layouts"].get(alias)
        if spec is None and "-" in alias:  # e.g. title-photo on a template without it: plain title
            spec = self.profile["layouts"].get(alias.split("-")[0])
        if spec is None:
            WARN.append(f"layout '{alias}' not in this template; using content. Names: {', '.join(self.profile['layouts'])}")
            spec = self.profile["layouts"]["content"]
        if isinstance(spec, dict):
            spec = spec.get(style) or spec.get("light") or next(iter(spec.values()))
        if spec not in self.layouts:
            die(f"profile names layout '{spec}' but the template has: {', '.join(self.layouts)}")
        return self.layouts[spec]


# ---------------------------------------------------------------- inline text
INLINE = re.compile(r"`([^`]+)`|\[([^\]]+)\]\{([^{}]+)\}|\[([^\]]+)\]\(([^)\s]+)\)|\*\*(.+?)\*\*|__(.+?)__"
                    r"|(?<![\w*])\*(?!\s)(.+?)(?<!\s)\*(?![\w*])|(?<![\w_])_(?!\s)(.+?)(?<!\s)_(?![\w_])")


def runs(text, fmt=None):
    fmt = fmt or {}
    out, pos = [], 0
    for m in INLINE.finditer(text):
        if m.start() > pos:
            out.append((text[pos:m.start()], fmt))
        g = m.groups()
        if g[0] is not None:
            out.append((g[0], {**fmt, "code": True}))
        elif g[1] is not None:
            f2 = dict(fmt)
            for tok in g[2].split():
                if tok.startswith("."):
                    f2[tok[1:]] = True
                elif "=" in tok:
                    k, v = tok.split("=", 1)
                    f2[k] = v
            out += runs(g[1], f2)
        elif g[3] is not None:
            out += [(t, {**f, "link": g[4]}) for t, f in runs(g[3], fmt)]
        elif g[5] is not None or g[6] is not None:
            out += runs(g[5] if g[5] is not None else g[6], {**fmt, "bold": True})
        else:
            out += runs(g[7] if g[7] is not None else g[8], {**fmt, "italic": True})
        pos = m.end()
    if pos < len(text):
        out.append((text[pos:], fmt))
    return out


def write_para(p, text, fmt=None, size=None, rgb=None):
    for t, f in runs(text, fmt):
        r = p.add_run()
        r.text = t
        if f.get("bold"):
            r.font.bold = True
        if f.get("italic"):
            r.font.italic = True
        if f.get("code"):
            r.font.name = "Courier New"
        if size:
            r.font.size = Pt(size)
        if f.get("size"):
            try:
                r.font.size = Pt(float(f["size"]))
            except ValueError:
                pass
        c = color(f["color"]) if f.get("color") else rgb
        if c:
            r.font.color.rgb = hexrgb(c)
        if f.get("link"):
            r.hyperlink.address = f["link"]


def no_bullet(p):
    pPr = p._p.get_or_add_pPr()
    for tag in ("a:buNone", "a:buChar", "a:buAutoNum"):
        for e in pPr.findall(qn(tag)):
            pPr.remove(e)
    pPr.set("indent", "0")
    pPr.set("marL", "0")
    _insert_bu(pPr, pPr.makeelement(qn("a:buNone"), {}))


def _insert_bu(pPr, el):
    """Bullet elements must come before tabLst/defRPr/extLst (PowerPoint is strict about order)."""
    for tag in ("a:tabLst", "a:defRPr", "a:extLst"):
        nxt = pPr.find(qn(tag))
        if nxt is not None:
            nxt.addprevious(el)
            return
    pPr.append(el)


# ---------------------------------------------------------------- slide model
class SlideSpec:
    def __init__(self, n):
        self.n = n
        self.h1 = self.h2 = None
        self.subtitle = []
        self.columns = [[]]
        self.layout = None
        self.style = None
        self.notes = []
        self.image = None
        self.table = []
        self.stats = []


def parse(md):
    lines = md.replace("\r\n", "\n").split("\n")
    fm = {}
    if lines and lines[0].strip() == "---":
        for i in range(1, len(lines)):
            if lines[i].strip() == "---":
                for l in lines[1:i]:
                    if ":" in l:
                        k, _, v = l.partition(":")
                        fm[k.strip().lower()] = v.strip().strip('"\'')
                lines = lines[i + 1:]
                break
    chunks, cur = [], []
    in_fence = False
    for l in lines:
        if l.strip().startswith("```"):
            in_fence = not in_fence
        if l.strip() == "---" and not in_fence:
            chunks.append(cur)
            cur = []
        else:
            cur.append(l)
    chunks.append(cur)
    slides = []
    for chunk in chunks:
        if not any(l.strip() for l in chunk):
            continue
        s = SlideSpec(len(slides) + 1)
        in_notes = False
        fence = None
        for l in chunk:
            t = l.strip()
            if fence is not None:
                if t.startswith("```"):
                    fence = None
                elif fence == "stats" and ":" in t:
                    k, _, v = t.partition(":")
                    s.stats.append((k.strip(), v.strip()))
                continue
            if t.startswith("```"):
                fence = t[3:].strip().lower() or "code"
                if fence != "stats":
                    WARN.append(f"slide {s.n}: ``` blocks other than stats are ignored on slides")
                continue
            m = re.match(r"^(layout|style|notes)\s*:\s*(.*)$", t, re.I)
            if m and not t.startswith(("-", "*")):
                key, val = m.group(1).lower(), m.group(2).strip()
                if key == "layout":
                    s.layout = val.lower()
                elif key == "style":
                    s.style = val.lower()
                else:
                    in_notes = True
                    if val:
                        s.notes.append(val)
                continue
            if in_notes:
                if t:
                    s.notes.append(t)
                continue
            if not t:
                continue
            if t.startswith("# "):
                s.h1 = t[2:].strip()
            elif t.startswith("## "):
                s.h2 = t[3:].strip()
            elif t == "+++":
                s.columns.append([])
            elif t.startswith("|"):
                s.table.append(t)
            elif re.match(r"^!\[[^\]]*\]\(([^)]+)\)", t):
                s.image = find_image(re.match(r"^!\[[^\]]*\]\(([^)]+)\)", t).group(1))
            elif s.h1 and not s.h2 and not any(s.columns):
                s.subtitle.append(t)
            else:
                lm = re.match(r"^(\s*)([-*+]|\d+[.)])\s+(.*)$", l)
                if lm:
                    level = min(len(lm.group(1).replace("\t", "    ")) // 2, 4)
                    s.columns[-1].append(("bullet", level, lm.group(3)))
                elif t.startswith("### "):
                    s.columns[-1].append(("head", 0, t[4:]))
                else:
                    s.columns[-1].append(("text", 0, t))
        slides.append(s)
    return fm, slides


# ---------------------------------------------------------------- building
def estimate_lines(items, width_in, size):
    cpl = max(10, width_in * 72 / (size * 0.52))
    total = 0.0
    for kind, level, text in items:
        plain = re.sub(r"[*_`]|\{[^}]*\}|\]\([^)]*\)", "", text)
        w = cpl - level * 4 - 2
        total += max(1, math.ceil(len(plain) / max(w, 8))) * (1.0 if level == 0 else 0.9) + 0.35
    return total


def fill_body(ph, items, dark_layout, colors, base=None):
    """Write bullet items into a body placeholder; shrink text if it won't fit."""
    tf = ph.text_frame
    tf.clear()
    tf.word_wrap = True
    width, height = ph.width / 914400, ph.height / 914400
    size = base or 28
    while size > 12 and estimate_lines(items, width, size) * size * 1.25 / 72 > height:
        size -= 1
    if estimate_lines(items, width, size) * size * 1.25 / 72 > height * 1.05:
        WARN.append(f"too much text for one slide ({len(items)} lines): split it into two slides")
    first = True
    for kind, level, text in items:
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        p.level = level
        rgb = colors["dark_text"] if (dark_layout and level > 0) else None  # template draws sub-bullets black on navy
        sz = size if level == 0 else size - 2
        if kind == "head":
            no_bullet(p)
            write_para(p, text, {"bold": True}, sz + 1, rgb)
        elif kind == "text":
            no_bullet(p)
            write_para(p, text, None, sz, rgb)
        else:
            write_para(p, text, None, sz, rgb)
    return size


def add_bullet(p, level, hexcol):
    pPr = p._p.get_or_add_pPr()
    pPr.set("marL", str(int(Inches(0.3 + 0.3 * level))))
    pPr.set("indent", str(int(-Inches(0.3))))
    bc = pPr.makeelement(qn("a:buClr"), {})
    clr = bc.makeelement(qn("a:srgbClr"), {"val": hexcol.lstrip("#")})
    bc.append(clr)
    _insert_bu(pPr, bc)
    _insert_bu(pPr, pPr.makeelement(qn("a:buChar"), {"char": "•"}))
    p.space_after = Pt(8)


def set_text(ph, text, size=None, rgb=None):
    tf = ph.text_frame
    tf.clear()
    write_para(tf.paragraphs[0], text, None, size, rgb)


def remove_shape(shape):
    el = shape._element
    el.getparent().remove(el)


def add_slide_number(ph):
    tf = ph.text_frame
    tf.clear()
    p = tf.paragraphs[0]._p
    fld = p.makeelement(qn("a:fld"), {"id": "{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}", "type": "slidenum"})
    t = fld.makeelement(qn("a:t"), {})
    t.text = "‹#›"
    fld.append(t)
    p.append(fld)


def draw_table(slide, rows, box, colors, dark):
    def cells(l):
        l = l.strip().strip("|")
        return [c.strip() for c in l.split("|")]
    head = cells(rows[0])
    body = [cells(r) for r in rows[1:] if not re.fullmatch(r"[\s|:\-]+", r)]
    aligns = []
    if len(rows) > 1 and re.fullmatch(r"[\s|:\-]+", rows[1]):
        for spec in cells(rows[1]):
            aligns.append(PP_ALIGN.RIGHT if spec.endswith(":") and not spec.startswith(":") else
                          PP_ALIGN.CENTER if spec.startswith(":") and spec.endswith(":") else PP_ALIGN.LEFT)
    n = len(head)
    body = [(r + [""] * n)[:n] for r in body]
    left, top, width, height = box
    rh = min(Inches(0.62), int(height * 0.92 / (len(body) + 1)))
    shape = slide.shapes.add_table(len(body) + 1, n, left, top, width, rh * (len(body) + 1))
    tbl = shape.table
    lens = [max([len(head[i])] + [len(r[i]) for r in body]) for i in range(n)]
    wts = [min(max(x, 4), 40) for x in lens]
    for i, w in enumerate(wts):
        tbl.columns[i].width = int(width * w / sum(wts))
    nb = len(body)
    size = 20 if nb <= 4 else 18 if nb <= 5 else 16 if nb <= 7 else 14 if nb <= 9 else 12
    if len(body) > 10:
        WARN.append(f"table has {len(body)} rows: too many for a slide, split it")
    hdr_fill = colors["accent"] if dark else colors["primary"]
    for ri, vals in enumerate([head] + body):
        for ci, v in enumerate(vals):
            c = tbl.cell(ri, ci)
            c.fill.solid()
            c.fill.fore_color.rgb = hexrgb(hdr_fill if ri == 0 else ("#FFFFFF" if ri % 2 else "#EEF1F6"))
            c.margin_left = c.margin_right = Inches(0.08)
            c.vertical_anchor = MSO_ANCHOR.MIDDLE
            tf = c.text_frame
            tf.clear()
            p = tf.paragraphs[0]
            if ci < len(aligns):
                p.alignment = aligns[ci]
            write_para(p, v, {"bold": True} if ri == 0 else None, size, "#FFFFFF" if ri == 0 else colors["light_text"])


def draw_stats(slide, stats, box, colors, dark):
    left, top, width, height = box
    n = len(stats)
    gap = Inches(0.3)
    w = int((width - gap * (n - 1)) / n)
    longest = max(max(len(v), 3) for _, v in stats)
    vsize = max(24, min(60 if n <= 3 else 48, int((w / 12700 - 16) / (longest * 0.7))))  # one size for all, fits the longest
    for i, (label, value) in enumerate(stats):
        x = left + i * (w + gap)
        tb = slide.shapes.add_textbox(x, top + Inches(0.3), w, Inches(2.2))
        tf = tb.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        write_para(p, value, {"bold": True}, vsize, colors["highlight"] if dark else colors["accent"])
        q = tf.add_paragraph()
        q.alignment = PP_ALIGN.CENTER
        write_para(q, label, None, 22 if n <= 3 else 18, colors["dark_text"] if dark else colors["primary"])


def style_small_text(ph, hexcol, font):
    for el in ph._element.iter(qn("a:r"), qn("a:fld")):
        rPr = el.find(qn("a:rPr"))
        if rPr is None:
            rPr = el.makeelement(qn("a:rPr"), {"lang": "en-US"})
            el.insert(0, rPr)
        for old in rPr.findall(qn("a:solidFill")) + rPr.findall(qn("a:latin")):
            rPr.remove(old)
        rPr.set("sz", "1200")
        fill = rPr.makeelement(qn("a:solidFill"), {})
        fill.append(fill.makeelement(qn("a:srgbClr"), {"val": hexcol.lstrip("#")}))
        rPr.insert(0, fill)
        rPr.append(rPr.makeelement(qn("a:latin"), {"typeface": font}))


def add_third_column(slide):
    """Layout has two content boxes: add a third and space all three evenly."""
    bph = sorted([p for p in slide.placeholders if re.search(r"BODY|OBJECT", str(p.placeholder_format.type))],
                 key=lambda p: p.left)
    if len(bph) != 2:
        return
    left, right, top, h = bph[0].left, bph[1].left + bph[1].width, bph[0].top, bph[0].height
    el = copy.deepcopy(bph[1]._element)
    el.xpath("./p:nvSpPr/p:cNvPr")[0].set("id", str(slide.shapes._next_shape_id))
    el.xpath(".//p:ph")[0].set("idx", "20")
    slide.shapes._spTree.append(el)
    third = [p for p in slide.placeholders if p.placeholder_format.idx == 20][0]
    gap = Inches(0.3)
    w = int((right - left - 2 * gap) / 3)
    for i, p in enumerate(bph + [third]):
        p.left, p.top, p.width, p.height = int(left + i * (w + gap)), top, w, h


def add_cropped_picture(slide, path, left, top, w, h):
    """Picture filling the box, cropped (not squashed). Returns the box."""
    pic = slide.shapes.add_picture(path, left, top, w, h)
    iw, ih = pic.image.size
    box, img = w / h, iw / ih
    if img > box:  # too wide: crop the sides
        c = (1 - box / img) / 2
        pic.crop_left = pic.crop_right = c
    else:
        c = (1 - img / box) / 2
        pic.crop_top = pic.crop_bottom = c
    return (left, top, w, h)


def build(md, template=None):
    fm, slides = parse(md)
    tpl = Template(template or fm.get("template") or DEFAULT_TEMPLATE, fm.get("accent"), fm.get("font"))
    prs = tpl.prs
    deck_style = fm.get("style", "light").lower()
    footer = fm.get("footer", "")
    numbers = fm.get("slide_numbers", "yes").lower() not in ("no", "false", "off")
    for idx, s in enumerate(slides):
        style = s.style or deck_style
        ncols = len([c for c in s.columns if c]) if len(s.columns) > 1 else 1
        if s.layout:
            alias = s.layout
        elif s.h1 and idx == 0:
            alias = "title"
        elif s.h1 and not s.h2:
            alias = "section"
        elif s.image:
            alias = "picture"
        elif ncols == 2:
            alias = "two-column"
        elif ncols >= 3:
            alias = "three-column"
            if ncols > 3:
                WARN.append(f"slide {s.n}: {ncols} columns; only 3 fit, extra columns were joined")
        else:
            alias = "content"
        L = tpl.layout(alias, style)
        slide = prs.slides.add_slide(L)
        cover = alias.startswith(("title", "section"))
        if tpl.plain:
            dark = cover or style == "dark"
            if dark:
                tpl.make_dark(slide)
        else:
            dark = L.name in tpl.dark
        if alias == "three-column" and ncols >= 3:
            add_third_column(slide)
        for lph in L.placeholders:  # python-pptx does not copy footer / slide number boxes: copy them
            lt = str(lph.placeholder_format.type)
            if not cover and (("FOOTER" in lt and footer) or ("SLIDE_NUMBER" in lt and numbers)):
                el = copy.deepcopy(lph._element)
                el.xpath("./*[1]/p:cNvPr")[0].set("id", str(slide.shapes._next_shape_id))  # unique shape id
                slide.shapes._spTree.append(el)
        title_text = s.h1 or s.h2 or ""
        bodies, used = [], set()
        pic = None
        content_box = None
        for ph in list(slide.placeholders):
            t = str(ph.placeholder_format.type)
            idx_ = ph.placeholder_format.idx
            if "TITLE" in t and "SUB" not in t:
                if title_text:
                    long_title = len(re.sub(r"[*_`]", "", title_text)) > 40 and "CENTER" not in t
                    set_text(ph, title_text, 30 if long_title else None)
                    used.add(idx_)
            elif "SUBTITLE" in t:
                if s.subtitle:
                    set_text(ph, " ".join(s.subtitle))
                    no_bullet(ph.text_frame.paragraphs[0])
                    used.add(idx_)
            elif "PICTURE" in t:
                pic = ph
            elif "BODY" in t or "OBJECT" in t:
                bodies.append(ph)
            elif "FOOTER" in t and footer:
                set_text(ph, footer)
                used.add(idx_)
            elif "SLIDE_NUMBER" in t and numbers:
                if "slidenum" not in ph._element.xml:
                    add_slide_number(ph)
                used.add(idx_)
        bodies.sort(key=lambda p: p.left)
        cols = [c for c in s.columns if c]
        if tpl.plain:  # footer and number: theme font, grey (white on navy)
            for ph in slide.placeholders:
                if re.search(r"FOOTER|SLIDE_NUMBER", str(ph.placeholder_format.type)):
                    style_small_text(ph, "#FFFFFF" if dark else "#7F7F7F", tpl.font)
        if s.subtitle and not cover and bodies and not cols:  # subtitle with no subtitle box: use the body
            set_text(bodies[0], " ".join(s.subtitle))
            no_bullet(bodies[0].text_frame.paragraphs[0])
            used.add(bodies[0].placeholder_format.idx)
            bodies = bodies[1:]
        picbox = None
        if pic is None and s.image and alias == "picture":  # layout has no photo area: photo on the left
            try:
                picbox = add_cropped_picture(slide, s.image, Inches(0.6), Inches(1.9),
                                             int(prs.slide_width * 0.44), prs.slide_height - Inches(2.7))
            except Exception as e:
                WARN.append(f"slide {s.n}: picture skipped: {e}")
        if tpl.plain and not dark and title_text:  # accent rule under the title
            ttl = slide.shapes.title
            if ttl is not None:
                y = ttl.top + ttl.height + Inches(0.02)
                line = slide.shapes.add_connector(1, ttl.left, y, ttl.left + Inches(1.6), y)
                line.line.color.rgb = hexrgb(tpl.colors["accent"])
                line.line.width = Pt(4)
        if bodies:
            content_box = (bodies[0].left, bodies[0].top, bodies[-1].left + bodies[-1].width - bodies[0].left, bodies[0].height)
        elif alias == "picture" and pic is not None:  # text area to the right of the photo
            content_box = (pic.left + pic.width + Inches(0.3), Inches(2.4), prs.slide_width - pic.width - Inches(1.2), Inches(4.0))
        elif picbox is not None:
            x = picbox[0] + picbox[2] + Inches(0.4)
            content_box = (x, picbox[1], prs.slide_width - x - Inches(0.6), picbox[3])
        if s.table or s.stats:
            box = content_box or (Inches(0.9), Inches(2.4), prs.slide_width - Inches(1.8), Inches(4.0))
            for b in bodies:
                remove_shape(b)
            bodies = []
            if s.table:
                draw_table(slide, s.table, box, tpl.colors, dark)
            else:
                draw_stats(slide, s.stats, box, tpl.colors, dark)
            if cols:
                WARN.append(f"slide {s.n}: bullets on a table/stats slide were left out; put them on their own slide")
        elif bodies:
            if len(cols) > len(bodies):
                merged = cols[:len(bodies) - 1] + [sum(cols[len(bodies) - 1:], [])]
                cols = merged
            sizes = []
            for ph, items in zip(bodies, cols):
                sizes.append(fill_body(ph, items, dark, tpl.colors))
                used.add(ph.placeholder_format.idx)
            if len(sizes) > 1 and len(set(sizes)) > 1:  # same text size in every column
                for ph, items in zip(bodies, cols):
                    fill_body(ph, items, dark, tpl.colors, base=min(sizes))
        elif cols and content_box:
            tb = slide.shapes.add_textbox(*content_box)
            tb.text_frame.word_wrap = True
            fill_body(tb, cols[0], False, tpl.colors, base=24)
            for p_, (kind, level, _t) in zip(tb.text_frame.paragraphs, cols[0]):
                if kind == "bullet":
                    add_bullet(p_, level, tpl.colors["highlight"] if dark else tpl.colors["accent"])
            if dark:
                for p in tb.text_frame.paragraphs:
                    for r in p.runs:
                        if r.font.color.type is None:
                            r.font.color.rgb = hexrgb(tpl.colors["dark_text"])
        elif cols:
            WARN.append(f"slide {s.n}: layout '{alias}' has no place for bullets; they were left out")
        if pic is not None:
            if s.image:
                try:
                    pic_idx = pic.placeholder_format.idx
                    pic.insert_picture(s.image)
                    used.add(pic_idx)
                except Exception as e:
                    WARN.append(f"slide {s.n}: picture skipped: {e}")
            else:
                WARN.append(f"slide {s.n}: picture layout but no ![](image) line; the photo area is empty")
        elif s.image and picbox is None:
            WARN.append(f"slide {s.n}: this layout has no picture area; image left out")
        for ph in list(slide.placeholders):  # no empty "Click to add text" boxes
            if ph.placeholder_format.idx not in used:
                remove_shape(ph)
        if s.notes:
            slide.notes_slide.notes_text_frame.text = "\n".join(s.notes)
        if not title_text and alias not in ("blank",):
            WARN.append(f"slide {s.n}: no ## title")
    return prs, len(slides)


def soffice_convert(src, fmt, outdir):
    r = subprocess.run(["soffice", f"-env:UserInstallation=file://{PROFILE}", "--headless", "--norestore",
                        "--convert-to", fmt, "--outdir", outdir, src], capture_output=True, text=True, timeout=240)
    out = os.path.join(outdir, os.path.splitext(os.path.basename(src))[0] + "." + fmt.split(":")[0])
    if not os.path.exists(out):
        die(f"LibreOffice could not convert to {fmt}: {r.stderr}")
    return out


def main():
    ap = argparse.ArgumentParser(description="Markdown -> PowerPoint deck from a template")
    ap.add_argument("markdown", nargs="?")
    ap.add_argument("--out")
    ap.add_argument("--template")
    ap.add_argument("--preview", action="store_true", help="render every slide to PNG (plus one overview image)")
    ap.add_argument("--open", action="store_true", help="open in LibreOffice Impress on an empty workspace")
    ap.add_argument("--syntax", action="store_true")
    ap.add_argument("--layouts", action="store_true", help="list the template's layout names")
    a = ap.parse_args()
    if a.layouts:
        t = Template(a.template or DEFAULT_TEMPLATE)
        print("layout names:", ", ".join(t.profile["layouts"]))
        return
    if a.syntax or not a.markdown:
        print(SYNTAX)
        return
    IMAGE_DIRS.insert(0, os.path.dirname(os.path.abspath(os.path.expanduser(a.markdown))))
    with open(os.path.expanduser(a.markdown), encoding="utf-8") as f:
        md = f.read()
    out = os.path.abspath(os.path.expanduser(a.out or os.path.splitext(os.path.expanduser(a.markdown))[0] + ".pptx"))
    ext = os.path.splitext(out)[1].lower()
    if ext not in (".pptx", ".odp", ".pdf"):
        die("--out must end in .pptx, .odp or .pdf")
    prs, n = build(md, a.template)
    for old in glob.glob(os.path.join(tempfile.gettempdir(), "mkdeck-*")):
        if time.time() - os.path.getmtime(old) > 86400:
            shutil.rmtree(old, ignore_errors=True)
    work = tempfile.mkdtemp(prefix="mkdeck-")
    stem = re.sub(r"[^\w.-]+", "_", os.path.splitext(os.path.basename(out))[0]) or "deck"
    pptx = os.path.join(work, stem + ".pptx")
    prs.save(pptx)
    os.makedirs(os.path.dirname(out), exist_ok=True)
    if ext == ".pptx":
        shutil.copy(pptx, out)
    else:
        shutil.copy(soffice_convert(pptx, "odp" if ext == ".odp" else "pdf:impress_pdf_Export", work), out)
    print(f"saved: {out} ({n} slides)")
    if a.preview:
        pdf = soffice_convert(pptx, "pdf:impress_pdf_Export", work)
        subprocess.run(["pdftoppm", "-png", "-r", "50", pdf, os.path.join(work, "slide")], check=True)
        pngs = sorted(glob.glob(os.path.join(work, "slide-*.png")))
        sheet = os.path.join(work, "overview.png")
        subprocess.run(["magick", "montage", *pngs, "-tile", "3x", "-geometry", "+6+6", "-background", "#777777", sheet],
                       capture_output=True)
        if os.path.exists(sheet):
            print(f"overview: {sheet}   (all slides in one image: look at this first)")
        for p in pngs:
            print(f"preview: {p}")
    for w in WARN:
        print(f"warning: {w}")
    if a.open:
        open_in_libreoffice(out, "--impress")


def open_in_libreoffice(path, app=None):
    """Open the result. On Omarchy/Hyprland: on an empty workspace; elsewhere: the desktop's default way."""
    cmd = ["libreoffice"] + ([app] if app else []) + [path]
    if shutil.which("hyprctl") and shutil.which("uwsm-app"):
        subprocess.run(["hyprctl", "dispatch", "workspace", "empty"], capture_output=True)
        cmd = ["setsid", "uwsm-app", "--"] + cmd
    elif not shutil.which("libreoffice") and shutil.which("xdg-open"):
        cmd = ["xdg-open", path]
    subprocess.Popen(cmd, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, start_new_session=True)
    print(f"opened: {path}")


if __name__ == "__main__":
    main()
