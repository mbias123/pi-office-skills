#!/usr/bin/env python3
"""mkdoc: turn a Markdown file into a polished LibreOffice document.

    python3 mkdoc.py doc.md --out ~/Documents/Name.docx [--preview] [--open]

Output format follows the --out extension: .odt, .docx, .pdf (or .fodt).
Standard library only. LibreOffice does the final conversion headless, with
its own profile, so it never collides with a LibreOffice window that is open.
Run with --syntax to print the supported Markdown.
"""
import argparse, base64, glob, html, os, re, shutil, struct, subprocess, sys, tempfile, time

SYNTAX = r"""
FRONT MATTER (optional, first lines of the file, between --- lines). Every key is optional.
  ---
  title: Individualized Education Program      (makes the title banner on page 1)
  subtitle: Annual Review 2026-27
  meta: Prepared May 4, 2026 · Maplewood School District   (small line under the subtitle)
  banner: yes            yes (coloured block) | minimal (big coloured title + line, no block) | no
  header: Maplewood School District     (top-left of every page; title goes top-right)
  footer: CONFIDENTIAL                  (bottom-left of every page)
  page_numbers: yes      yes | no
  logo: /abs/path/logo.png              (small image at the left of the header)
  toc: no                yes = table of contents after the banner (## and ### headings)
  theme: teal            teal | navy | plum | forest | slate | crimson | amber
  accent: #003366        any colour (hex or name), overrides the theme colour
  font: sans             sans | serif | office   (preset font pairs)
  body_font: Noto Serif  any installed font, overrides font
  heading_font: Noto Sans
  font_size: 10.5        body text size in pt; everything else scales with it
  line_spacing: 1.3      1 | 1.15 | 1.5 | 2 ...
  align: left            left | justify
  margins: 0.85          page margins in inches
  paper: letter          letter | a4
  orientation: portrait  portrait | landscape
  ---

BLOCKS:
  # Heading 1 / ## Heading 2 / ### Heading 3
  Plain paragraphs. Inline: **bold**, *italic*, `code`, ~~strike~~, ==highlight==, [link](https://x.y), <br>
  - bullet  (indent 2 spaces to nest)      1. numbered      - [ ] open box   - [x] checked box
  | pipe | table |  first row is the header; |:---| left, |:---:| centre, |---:| right
  > plain quote
  > [!NOTE] Optional title     (also [!TIP] [!WARNING] [!IMPORTANT]) then more > lines = callout box
  ---            thin divider line
  \newpage       page break
  ![Caption text](/abs/path/picture.png){width=60%}     PNG or JPEG, embedded

STYLE ATTRIBUTES  {...}  (classes start with a dot; values are key=value; combine freely)
  On a heading or paragraph, at the end of its line:
    ## Budget Summary {color=red}
    This paragraph is centred and larger. {.center size=13}
    Important notice text. {.bold color=#B3261E bg=yellow}
    classes: .center .right .justify .left .bold .italic .underline .small .large
    keys:    color=  bg=  size=(pt)  font=("Font Name" or Font_Name)  indent=(inches)
  Inline, on any words:  [these words]{color=red .bold}   [boxed]{bg=#FFF3A3}   [big]{size=16}
  On a table: put one line straight after the table:
    {widths=3,1,1 header=navy zebra=no size=9 .compact}
  On one cell: at the end of the cell text:
    | Total {.bold bg=#FFF3A3} | 42 {.bold} |
    | Merged across 3 columns {span=3} | | | 7 |      (span eats the next cells)
    | Overdue {rowbg=#FBE3E1} | ... |                    (colours the whole row)
  Colours: hex like #1F3A68, or a name: red orange amber yellow green teal blue navy purple pink brown gray black white
    (as bg=, names give a light shade: bg=yellow is a soft highlight)

LAYOUT BLOCKS:
  ::: columns=2          text between this line and ::: flows in 2 (or 3) columns
  ...
  :::

FENCED BLOCKS:
  ```info            key/value grid (4 columns; ```info cols=2 for 2)
  Student: Maya Thompson
  ```
  ```stats           row of big numbers (2-5 items)
  Attendance: 96%
  ```
  ```signatures      signature + date lines, one per line
  Parent/Guardian
  ```
  ```                any other fence = monospace code block
"""

THEMES = {  # accent, dark accent, light tint, rule/border
    "teal":    ("#1F6E6B", "#134846", "#E6F2F1", "#B9D4D2"),
    "navy":    ("#1F3A68", "#14274A", "#E8EDF6", "#BCC8DD"),
    "plum":    ("#6B2F6B", "#4A1F4A", "#F4EAF4", "#D9C2D9"),
    "forest":  ("#2E6B3A", "#1E4A27", "#EAF3EB", "#C2D9C6"),
    "slate":   ("#3E4C5E", "#283240", "#EDF0F3", "#C7CED6"),
    "crimson": ("#9B2335", "#6E1825", "#F8E9EB", "#E2BFC5"),
    "amber":   ("#A65E00", "#734100", "#FBF1E3", "#E8D0AE"),
}
FG = {"red": "#B3261E", "orange": "#C25E00", "amber": "#A65E00", "yellow": "#9A7B00", "green": "#2E7D4F",
      "teal": "#1F6E6B", "blue": "#1F5FAD", "navy": "#1F3A68", "purple": "#6B2F6B", "pink": "#B0306A",
      "brown": "#6D4C41", "gray": "#555555", "grey": "#555555", "black": "#222222", "white": "#FFFFFF",
      "crimson": "#9B2335", "forest": "#2E6B3A", "slate": "#3E4C5E", "plum": "#6B2F6B", "gold": "#A67C00"}
BG = {"red": "#FBE3E1", "orange": "#FDEBD6", "amber": "#FBF1E3", "yellow": "#FFF3A3", "green": "#E3F2E6",
      "teal": "#E2F0EF", "blue": "#E3EDF9", "navy": "#E8EDF6", "purple": "#F1E6F1", "pink": "#FBE6EF",
      "brown": "#F1EAE6", "gray": "#EEEEEE", "grey": "#EEEEEE", "black": "#222222", "white": "#FFFFFF",
      "crimson": "#F8E9EB", "forest": "#EAF3EB", "slate": "#EDF0F3", "plum": "#F4EAF4", "gold": "#FFF3C4",
      "none": "transparent"}
CALLOUTS = {  # colour, tint, default title
    "NOTE": (None, None, "Note"),
    "TIP": ("#2E7D4F", "#E8F4EC", "Tip"),
    "WARNING": ("#A65E00", "#FBF1E3", "Warning"),
    "IMPORTANT": ("#B3261E", "#FBE9E7", "Important"),
}
FONTS = {  # body, headings, mono
    "sans": ("Noto Sans", "Noto Sans", "JetBrainsMono Nerd Font"),
    "serif": ("Noto Serif", "Noto Sans", "JetBrainsMono Nerd Font"),
    "office": ("Arial", "Arial", "Courier New"),
}
PAPER = {"letter": (8.5, 11.0), "a4": (8.27, 11.69)}

NS = ('xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" '
      'xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" '
      'xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" '
      'xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" '
      'xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" '
      'xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" '
      'xmlns:xlink="http://www.w3.org/1999/xlink" '
      'xmlns:dc="http://purl.org/dc/elements/1.1/" '
      'xmlns:meta="urn:oasis:names:tc:opendocument:xmlns:meta:1.0" '
      'xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" '
      'office:version="1.3" office:mimetype="application/vnd.oasis.opendocument.text"')

WARNINGS = []
DOC = None  # the document being built (inline() needs it for span styles)


def warn(msg):
    if msg not in WARNINGS:
        WARNINGS.append(msg)


def esc(s):
    return html.escape(s, quote=True)


# ---------------------------------------------------------------- colours, attributes
def color(v, light=False):
    """'red' / '#abc' / '#aabbcc' -> '#AABBCC'. light=True gives the soft background shade for names."""
    v = v.strip().strip('"\'').lower()
    table = BG if light else FG
    if v in table:
        return table[v]
    if re.fullmatch(r"#?[0-9a-f]{6}", v):
        return "#" + v.lstrip("#").upper()
    if re.fullmatch(r"#?[0-9a-f]{3}", v):
        return "#" + "".join(c * 2 for c in v.lstrip("#")).upper()
    warn(f"unknown colour '{v}' (use a hex code like #1F3A68 or a name like red, blue, navy)")
    return None


def mix(hexcol, other, t):
    a = [int(hexcol[i:i + 2], 16) for i in (1, 3, 5)]
    b = [int(other[i:i + 2], 16) for i in (1, 3, 5)]
    return "#" + "".join(f"{round(x + (y - x) * t):02X}" for x, y in zip(a, b))


ATTR_TOKEN = re.compile(r'\.[\w-]+|[\w-]+=(?:"[^"]*"|[^\s"]+)')
ATTR_TAIL = re.compile(r'\s*\{([^{}]*)\}\s*$')


def parse_attrs(body):
    """'.center color=red size=12' -> dict, or None if it doesn't look like attributes."""
    body = body.strip()
    if not body:
        return None
    toks = ATTR_TOKEN.findall(body)
    if not toks or "".join(toks).replace(" ", "") != body.replace(" ", ""):
        return None
    out = {"classes": set()}
    for t in toks:
        if t.startswith("."):
            out["classes"].add(t[1:].lower())
        else:
            k, _, v = t.partition("=")
            out[k.lower()] = v.strip('"')
    return out


def split_attrs(text):
    """'Some text {.center}' -> ('Some text', attrs) ; attrs None when absent."""
    m = ATTR_TAIL.search(text)
    if m and not text[:m.start()].endswith("]"):  # "[words]{...}" is an inline span, not a line attribute
        a = parse_attrs(m.group(1))
        if a is not None:
            return text[:m.start()].rstrip(), a
    return text, None


def fnum(v, default=None):
    try:
        return float(str(v).replace("pt", "").replace("in", "").strip())
    except (TypeError, ValueError):
        return default


def text_props(a):
    """attribute dict -> ODF text-properties attributes."""
    if not a:
        return ""
    p, c = [], a.get("classes", set())
    if "bold" in c:
        p.append('fo:font-weight="bold"')
    if "italic" in c:
        p.append('fo:font-style="italic"')
    if "underline" in c:
        p.append('style:text-underline-style="solid" style:text-underline-width="auto" style:text-underline-color="font-color"')
    if "strike" in c:
        p.append('style:text-line-through-style="solid"')
    if "caps" in c or "uppercase" in c:
        p.append('fo:text-transform="uppercase"')
    if a.get("color") and color(a["color"]):
        p.append(f'fo:color="{color(a["color"])}"')
    if a.get("highlight"):
        col = color(a["highlight"], light=True)
        if col:
            p.append(f'fo:background-color="{col}"')
    size = fnum(a.get("size"))
    if size:
        p.append(f'fo:font-size="{size}pt"')
    elif "small" in c:
        p.append('fo:font-size="85%"')
    elif "large" in c:
        p.append('fo:font-size="125%"')
    if a.get("font"):
        f = a["font"].replace("_", " ")
        DOC.fonts.add(f)
        p.append(f'style:font-name="{esc(f)}"')
    return " ".join(p)


def para_props(a):
    if not a:
        return ""
    p, c = [], a.get("classes", set())
    for cls, val in (("center", "center"), ("right", "end"), ("justify", "justify"), ("left", "start")):
        if cls in c:
            p.append(f'fo:text-align="{val}"')
    if a.get("bg"):
        col = color(a["bg"], light=True)
        if col:
            p.append(f'fo:background-color="{col}" fo:padding="0.06in"')
    ind = fnum(a.get("indent"))
    if ind is not None:
        p.append(f'fo:margin-left="{ind}in"')
    if "keep" in c:
        p.append('fo:keep-with-next="always"')
    return " ".join(p)


# ---------------------------------------------------------------- inline text
def inline(s):
    """Markdown inline -> ODF text content (already XML-escaped)."""
    codes = []

    def keep_code(m):
        codes.append(m.group(1))
        return f"\x00{len(codes) - 1}\x00"

    s = re.sub(r"(<br\s*/?>)\s+", r"\1", s)
    s = re.sub(r"`([^`]+)`", keep_code, s)
    s = esc(s)
    s = re.sub(r"&lt;br\s*/?&gt;", "<text:line-break/>", s)

    def span(m):
        a = parse_attrs(html.unescape(m.group(2)))
        if a is None:
            return m.group(0)
        if a.get("bg"):
            a["highlight"] = a.pop("bg")
        return f'<text:span text:style-name="{DOC.tstyle(a)}">{m.group(1)}</text:span>'

    s = re.sub(r"\[([^\]]+)\]\{([^{}]+)\}", span, s)
    s = re.sub(r"\[([^\]]+)\]\(([^)\s]+)\)",
               lambda m: f'<text:a xlink:type="simple" xlink:href="{m.group(2)}" text:style-name="Link">{m.group(1)}</text:a>', s)
    s = re.sub(r"\*\*(.+?)\*\*", r'<text:span text:style-name="Strong">\1</text:span>', s)
    s = re.sub(r"__(.+?)__", r'<text:span text:style-name="Strong">\1</text:span>', s)
    s = re.sub(r"(?<![\w*])\*(?!\s)(.+?)(?<!\s)\*(?![\w*])", r'<text:span text:style-name="Em">\1</text:span>', s)
    s = re.sub(r"(?<![\w_])_(?!\s)(.+?)(?<!\s)_(?![\w_])", r'<text:span text:style-name="Em">\1</text:span>', s)
    s = re.sub(r"~~(.+?)~~", r'<text:span text:style-name="Strike">\1</text:span>', s)
    s = re.sub(r"==(.+?)==", r'<text:span text:style-name="Mark">\1</text:span>', s)
    s = re.sub(r"\x00(\d+)\x00", lambda m: f'<text:span text:style-name="Code">{esc(codes[int(m.group(1))])}</text:span>', s)
    s = re.sub(r"  +", lambda m: " " + f'<text:s text:c="{len(m.group(0)) - 1}"/>', s)
    return s


# ---------------------------------------------------------------- images
def image_size(path):
    with open(path, "rb") as f:
        data = f.read()
    if data[:8] == b"\x89PNG\r\n\x1a\n":
        w, h = struct.unpack(">II", data[16:24])
        return data, w, h
    if data[:2] == b"\xff\xd8":
        i = 2
        while i < len(data) - 9:
            if data[i] != 0xFF:
                i += 1
                continue
            marker = data[i + 1]
            if marker in (0xC0, 0xC1, 0xC2, 0xC3, 0xC5, 0xC6, 0xC7, 0xC9, 0xCA, 0xCB, 0xCD, 0xCE, 0xCF):
                h, w = struct.unpack(">HH", data[i + 5:i + 9])
                return data, w, h
            seglen = struct.unpack(">H", data[i + 2:i + 4])[0]
            i += 2 + seglen
    raise ValueError(f"{path}: only PNG and JPEG images are supported")


def font_installed(name):
    try:
        r = subprocess.run(["fc-list", f":family={name}", "family"], capture_output=True, text=True, timeout=10)
        return bool(r.stdout.strip())
    except (OSError, subprocess.SubprocessError):
        return True


# ---------------------------------------------------------------- builder
class Doc:
    def __init__(self, fm):
        self.fm = fm
        theme = fm.get("theme", "teal").lower()
        if theme not in THEMES:
            warn(f"unknown theme '{theme}', using teal")
            theme = "teal"
        self.accent, self.dark, self.tint, self.rule = THEMES[theme]
        if fm.get("accent"):
            a = color(fm["accent"])
            if a:
                self.accent, self.dark = a, mix(a, "#000000", 0.35)
                self.tint, self.rule = mix(a, "#FFFFFF", 0.9), mix(a, "#FFFFFF", 0.68)
        font = fm.get("font", "sans").lower()
        if font not in FONTS:
            warn(f"unknown font preset '{font}' (sans | serif | office); for a specific font use body_font:")
        self.body_font, self.head_font, self.mono_font = FONTS.get(font, FONTS["sans"])
        if fm.get("body_font"):
            self.body_font = fm["body_font"]
        if fm.get("heading_font"):
            self.head_font = fm["heading_font"]
        for f in {self.body_font, self.head_font}:
            if f not in ("Arial", "Courier New", "Times New Roman") and not font_installed(f):
                warn(f"font '{f}' is not installed; LibreOffice will substitute. Installed choices include Noto Sans, Noto Serif, Liberation Sans, Liberation Serif, Adwaita Sans")
        self.fonts = {self.body_font, self.head_font, self.mono_font, "DejaVu Sans"}
        self.size = fnum(fm.get("font_size"), 10.5) or 10.5
        ls = fnum(fm.get("line_spacing"), None)
        self.line = int(ls * 100) if ls and ls < 5 else (int(ls) if ls else 132)
        self.justify = fm.get("align", "left").lower() == "justify"
        self.margin = fnum(fm.get("margins"), 0.85) or 0.85
        pw, ph = PAPER.get(fm.get("paper", "letter").lower(), PAPER["letter"])
        if fm.get("orientation", "portrait").lower() == "landscape":
            pw, ph = ph, pw
        self.pw, self.ph = pw, ph
        self.content_w = pw - 2 * self.margin
        self.out = []
        self.auto = []  # automatic styles
        self.cache = {}
        self.n = 0
        self.pending_break = False
        self.headings = []  # (level, text, bookmark) for the TOC

    def uid(self, prefix):
        self.n += 1
        return f"{prefix}{self.n}"

    def pt(self, base):
        """scale a size designed for 10.5pt body text."""
        return round(base * self.size / 10.5, 1)

    # ---- derived styles
    def derived(self, family, parent, props, text=""):
        key = (family, parent, props, text)
        if key in self.cache:
            return self.cache[key]
        name = self.uid("A")
        par = f' style:parent-style-name="{parent}"' if parent else ""
        inner = ""
        if family == "paragraph":
            inner = f"<style:paragraph-properties {props}/>" + (f"<style:text-properties {text}/>" if text else "")
        elif family == "text":
            inner = f"<style:text-properties {props}/>"
        elif family == "table-cell":
            inner = f"<style:table-cell-properties {props}/>"
        self.auto.append(f'<style:style style:name="{name}" style:family="{family}"{par}>{inner}</style:style>')
        self.cache[key] = name
        return name

    def tstyle(self, a):
        return self.derived("text", None, text_props(a) or 'fo:font-weight="inherit"')

    def styled(self, parent, a):
        """paragraph style = parent + attributes + pending page break."""
        props = para_props(a)
        if self.pending_break:
            props += ' fo:break-before="page"'
            self.pending_break = False
        tp = text_props(a)
        if not props and not tp:
            return parent
        return self.derived("paragraph", parent, props, tp)

    def pstyle(self, style):
        return self.styled(style, None)

    def para(self, text, style="Body"):
        text, a = split_attrs(text)
        self.out.append(f'<text:p text:style-name="{self.styled(style, a)}">{inline(text)}</text:p>')

    def heading(self, level, text):
        text, a = split_attrs(text)
        if a and a.get("color") and level == 1 and color(a["color"]):  # recolour the underline too
            a = dict(a)
            extra = f' fo:border-bottom="1.1pt solid {color(a["color"])}"'
        else:
            extra = ""
        st = self.styled(f"H{level}", a)
        if getattr(self, "in_section", False):  # keep-with-next breaks LibreOffice column balancing
            extra += ' fo:keep-with-next="auto"'
        if extra:
            st = self.derived("paragraph", st, extra.strip())
        bm = f"_h{len(self.headings) + 1}"
        self.headings.append((level, text, bm))
        self.out.append(f'<text:h text:style-name="{st}" text:outline-level="{level}"><text:bookmark text:name="{bm}"/>{inline(text)}</text:h>')

    # ---- tables
    def table(self, widths, rows, header_rows=0, margin_bottom=0.14, keep=False):
        """widths: inches per column; rows: list of list of (cell_xml, cell_style[, span])."""
        name = self.uid("T")
        total = sum(widths)
        brk = ' fo:break-before="page"' if self.pending_break else ""
        self.pending_break = False
        self.auto.append(f'<style:style style:name="{name}" style:family="table"><style:table-properties style:width="{total:.3f}in" '
                         f'table:align="left" fo:margin-top="0in" fo:margin-bottom="0in"{brk} style:may-break-between-rows="true"/></style:style>')
        cols = ""
        for i, w in enumerate(widths):
            cname = f"{name}c{i}"
            self.auto.append(f'<style:style style:name="{cname}" style:family="table-column"><style:table-column-properties '
                             f'style:column-width="{w:.3f}in" style:rel-width="{int(w * 1000)}*"/></style:style>')
            cols += f'<table:table-column table:style-name="{cname}"/>'
        rowstyle = ""
        if keep:
            rname = f"{name}r"
            self.auto.append(f'<style:style style:name="{rname}" style:family="table-row"><style:table-row-properties fo:keep-together="always"/></style:style>')
            rowstyle = f' table:style-name="{rname}"'

        def row_xml(r):
            x = f"<table:table-row{rowstyle}>"
            for c in r:
                cx, st = c[0], c[1]
                span = c[2] if len(c) > 2 else 1
                sp = f' table:number-columns-spanned="{span}"' if span > 1 else ""
                x += f'<table:table-cell table:style-name="{st}"{sp} office:value-type="string">{cx}</table:table-cell>'
                x += "<table:covered-table-cell/>" * (span - 1)
            return x + "</table:table-row>"

        x = f'<table:table table:name="{name}" table:style-name="{name}">{cols}'
        if header_rows:
            x += "<table:table-header-rows>" + "".join(row_xml(r) for r in rows[:header_rows]) + "</table:table-header-rows>"
        x += "".join(row_xml(r) for r in rows[header_rows:]) + "</table:table>"
        self.out.append(x)
        # Word merges touching tables and drops table margins: a small spacer paragraph keeps them apart
        sp = "SpacerL" if margin_bottom >= 0.2 else "Spacer"
        self.out.append(f'<text:p text:style-name="{sp}"/>')

    def md_table(self, lines, opts=None):
        opts = opts or {"classes": set()}

        def cells(l):
            l = l.strip()
            if l.startswith("|"):
                l = l[1:]
            if l.endswith("|"):
                l = l[:-1]
            return [c.strip() for c in re.split(r"(?<!\\)\|", l)]

        head = cells(lines[0])
        aligns = ["left"] * len(head)
        body_lines = lines[1:]
        if body_lines and re.fullmatch(r"[\s|:\-]+", body_lines[0]):
            for i, spec in enumerate(cells(body_lines[0])[:len(head)]):
                if spec.startswith(":") and spec.endswith(":"):
                    aligns[i] = "center"
                elif spec.endswith(":"):
                    aligns[i] = "end"
            body_lines = body_lines[1:]
        body = [cells(l) for l in body_lines]
        ncol = len(head)
        body = [(r + [""] * ncol)[:ncol] for r in body]
        plain = lambda v: split_attrs(v)[0]
        # numeric columns align right automatically
        for i in range(ncol):
            vals = [plain(r[i]) for r in body if plain(r[i])]
            if vals and aligns[i] == "left" and all(re.fullmatch(r"[$€£]?[-+]?[\d,.]+%?", v) for v in vals):
                aligns[i] = "end"
        # widths: given, or from content length
        widths = None
        if opts.get("widths"):
            try:
                ws = [float(x) for x in opts["widths"].split(",")]
                if len(ws) == ncol:
                    widths = [self.content_w * w / sum(ws) for w in ws]
                else:
                    warn(f"table widths= has {len(ws)} numbers but the table has {ncol} columns")
            except ValueError:
                warn(f"table widths= must be numbers like 3,1,1")
        if not widths:
            lens = [max([len(re.sub(r"[*`_]", "", plain(head[i])))] + [len(re.sub(r"[*`_]", "", plain(r[i]))) for r in body]) for i in range(ncol)]
            weights = [min(max(l, 4), 40) for l in lens]
            widths = [self.content_w * w / sum(weights) for w in weights]
        # table-level styles
        c = opts.get("classes", set())
        size = fnum(opts.get("size"))
        compact = "compact" in c
        pad = ('fo:padding-left="0.06in" fo:padding-right="0.06in" fo:padding-top="0.02in" fo:padding-bottom="0.02in"' if compact else
               'fo:padding-left="0.08in" fo:padding-right="0.08in" fo:padding-top="0.045in" fo:padding-bottom="0.045in"')
        hcol = color(opts["header"]) if opts.get("header") else None
        hcol = hcol or self.accent
        zebra = opts.get("zebra", "yes").lower() not in ("no", "off", "false")
        border = color(opts["border"]) if opts.get("border") else self.rule

        def cell_style(bg, head_cell=False):
            b = hcol if head_cell else border
            return self.derived("table-cell", None, f'fo:background-color="{bg}" {pad} fo:border="0.5pt solid {b}"')

        tsize = f'fo:font-size="{size}pt"' if size else ""
        pmap = {"left": "TC", "center": "TCc", "end": "TCr"}
        hmap = {"left": "TH", "center": "THc", "end": "THr"}

        def build_row(vals, head_row, n):
            row, k = [], 0
            rowbg = None
            for v in vals:
                _, a = split_attrs(v)
                if a and a.get("rowbg"):
                    rowbg = color(a["rowbg"], light=True)
            while k < len(vals):
                text, a = split_attrs(vals[k])
                a = a or {"classes": set()}
                span = max(1, min(int(fnum(a.get("span"), 1)), len(vals) - k))
                for extra in vals[k + 1:k + span]:
                    if plain(extra):
                        warn(f"span={span} covers a cell that has text ('{plain(extra)[:20]}'); leave covered cells empty")
                if head_row:
                    bg = hcol
                else:
                    bg = (self.tint if (zebra and n % 2) else "#FFFFFF")
                    bg = rowbg or bg
                if a.get("bg"):
                    bg = color(a["bg"], light=True) or bg
                st = cell_style(bg, head_row)
                al = aligns[k]
                if "center" in a["classes"]:
                    al = "center"
                elif "right" in a["classes"]:
                    al = "end"
                elif "left" in a["classes"]:
                    al = "left"
                base = (hmap if head_row else pmap)[al]
                tp = " ".join(x for x in (tsize, text_props({k2: v2 for k2, v2 in a.items() if k2 != "bg"})) if x)
                pst = self.derived("paragraph", base, "", tp) if tp else base
                parts = re.split(r"<br\s*/?>", text) if text else [""]
                cx = "".join(f'<text:p text:style-name="{pst}">{inline(p.strip())}</text:p>' for p in parts)
                row.append((cx, st, span))
                k += span
            return row

        rows = [build_row(head, True, 0)] + [build_row(r, False, n) for n, r in enumerate(body)]
        self.table(widths, rows, header_rows=1)

    def info(self, lines, cols=4):
        pairs = []
        for l in lines:
            if not l.strip():
                continue
            k, _, v = l.partition(":")
            pairs.append((k.strip(), v.strip()))
        per_row = 2 if cols >= 4 else 1
        kw, vw = (1.25, self.content_w / 2 - 1.25) if per_row == 2 else (1.9, self.content_w - 1.9)
        widths = [kw, vw] * per_row
        rows = []
        for i in range(0, len(pairs), per_row):
            chunk = pairs[i:i + per_row]
            while len(chunk) < per_row:
                chunk.append(("", ""))
            row = []
            for k, v in chunk:
                row.append((f'<text:p text:style-name="InfoKey">{inline(k)}</text:p>', "cKey"))
                row.append((f'<text:p text:style-name="TC">{inline(v)}</text:p>', "cVal"))
            rows.append(row)
        self.table(widths, rows)

    def stats(self, lines):
        items = []
        for l in lines:
            if l.strip():
                k, _, v = l.partition(":")
                items.append((k.strip(), v.strip()))
        if not items:
            return
        gap = 0.12
        n = len(items)
        w = (self.content_w - gap * (n - 1)) / n
        widths, row = [], []
        for i, (k, v) in enumerate(items):
            if i:
                widths.append(gap)
                row.append(('<text:p text:style-name="TC"/>', "cPlain"))
            widths.append(w)
            row.append((f'<text:p text:style-name="StatValue">{inline(v)}</text:p><text:p text:style-name="StatLabel">{inline(k)}</text:p>', "cStat"))
        self.table(widths, [row], keep=True)

    def signatures(self, lines):
        names = [l.strip() for l in lines if l.strip()]
        sw, gw, dw = self.content_w - 2.2, 0.3, 1.9
        rows = []
        for nm in names:
            rows.append([('<text:p text:style-name="TC"/>', "cSign"), ('<text:p text:style-name="TC"/>', "cPlain"), ('<text:p text:style-name="TC"/>', "cSign")])
            rows.append([(f'<text:p text:style-name="SignLabel">{inline(nm)}</text:p>', "cPlain"), ('<text:p text:style-name="TC"/>', "cPlain"),
                         ('<text:p text:style-name="SignLabel">Date</text:p>', "cPlain")])
        self.table([sw, gw, dw], rows, keep=True)

    def callout(self, kind, title, body_lines):
        if kind not in CALLOUTS:
            warn(f"unknown callout [!{kind}] (use NOTE, TIP, WARNING or IMPORTANT)")
        col, tint, default_title = CALLOUTS.get(kind, CALLOUTS["NOTE"])
        col, tint = col or self.accent, tint or self.tint
        title, a = split_attrs(title)
        if a and a.get("color"):
            col = color(a["color"]) or col
            tint = mix(col, "#FFFFFF", 0.9)
        if a and a.get("bg"):
            tint = color(a["bg"], light=True) or tint
        name = self.derived("table-cell", None, f'fo:background-color="{tint}" fo:padding-left="0.14in" fo:padding-right="0.14in" '
                            f'fo:padding-top="0.08in" fo:padding-bottom="0.08in" fo:border-left="3pt solid {col}" '
                            f'fo:border-right="none" fo:border-top="none" fo:border-bottom="none"')
        tname = self.derived("paragraph", "TC", 'fo:margin-bottom="0.03in"', f'fo:color="{col}" fo:font-weight="bold"')
        x = f'<text:p text:style-name="{tname}">{inline(title or default_title)}</text:p>'
        for para in split_paras(body_lines):
            ptxt, pa = split_attrs(para)
            st = self.derived("paragraph", "CallBody", para_props(pa), text_props(pa)) if pa else "CallBody"
            x += f'<text:p text:style-name="{st}">{inline(ptxt)}</text:p>'
        self.table([self.content_w], [[(x, name)]], keep=True)

    def banner(self, style="yes"):
        fm = self.fm
        if style == "minimal":
            self.out.append(f'<text:p text:style-name="MinTitle">{inline(fm["title"])}</text:p>')
            if fm.get("subtitle"):
                self.out.append(f'<text:p text:style-name="MinSub">{inline(fm["subtitle"])}</text:p>')
            if fm.get("meta"):
                self.out.append(f'<text:p text:style-name="MinMeta">{inline(fm["meta"])}</text:p>')
            self.out.append('<text:p text:style-name="MinRule"/>')
            return
        x = f'<text:p text:style-name="BannerTitle">{inline(fm["title"])}</text:p>'
        if fm.get("subtitle"):
            x += f'<text:p text:style-name="BannerSub">{inline(fm["subtitle"])}</text:p>'
        if fm.get("meta"):
            x += f'<text:p text:style-name="BannerMeta">{inline(fm["meta"])}</text:p>'
        x += '<text:p text:style-name="BannerPad"/>'
        self.table([self.content_w], [[(x, "cBanner")]], margin_bottom=0.22)

    def toc_placeholder(self):
        self.out.append("\x00TOC\x00")

    def toc_xml(self):
        heads = [h for h in self.headings if h[0] in (2, 3)] or [h for h in self.headings if h[0] == 1]
        if not heads:
            return ""
        x = '<text:p text:style-name="TocTitle">Contents</text:p>'
        top = min(h[0] for h in heads)
        for level, text, bm in heads:
            st = "Toc1" if level == top else "Toc2"
            x += (f'<text:p text:style-name="{st}"><text:a xlink:type="simple" xlink:href="#{bm}" text:style-name="TocLink">{inline(split_attrs(text)[0])}</text:a>'
                  f'<text:tab/><text:bookmark-ref text:reference-format="page" text:ref-name="{bm}">1</text:bookmark-ref></text:p>')
        return x + '<text:p text:style-name="SpacerL"/>'

    def bullets(self, items):
        """items: list of (indent, kind, text) where kind is 'ul'|'ol'|'todo'|'done'."""
        def build(i, base):
            kind = "ol" if items[i][1] == "ol" else "ul"
            style = "Numbers" if kind == "ol" else ("Checks" if items[i][1] in ("todo", "done") else "Bullets")
            entries = []  # each entry: inner xml of one list-item (nested lists appended)
            while i < len(items) and items[i][0] >= base:
                ind, k, t = items[i]
                if ind > base:
                    sub, i = build(i, ind)
                    if entries:
                        entries[-1] += sub
                    else:
                        entries.append(sub)
                    continue
                t, a = split_attrs(t)
                if k in ("todo", "done"):
                    box = "☑" if k == "done" else "☐"
                    st = self.styled("ListPlain", a) if a else "ListPlain"
                    entries.append(f'<text:p text:style-name="{st}"><text:span text:style-name="Box">{box}</text:span> {inline(t)}</text:p>')
                else:
                    st = self.styled("ListPara", a) if a else "ListPara"
                    entries.append(f'<text:p text:style-name="{st}">{inline(t)}</text:p>')
                i += 1
            x = f'<text:list text:style-name="{style}">' + "".join(f"<text:list-item>{e}</text:list-item>" for e in entries)
            return x + "</text:list>", i

        brk = self.pending_break
        self.pending_break = False
        xml, _ = build(0, items[0][0])
        if brk:  # put the break on the first list paragraph
            m = re.search(r'text:style-name="(List(?:Para|Plain)|A\d+)"', xml)
            if m:
                self.pending_break = True
                name = self.pstyle(m.group(1))
                xml = xml[:m.start()] + f'text:style-name="{name}"' + xml[m.end():]
        self.out.append(xml)

    def image_frame(self, path, width, max_h=None):
        data, w, h = image_size(os.path.expanduser(path))
        height = width * h / w
        if max_h and height > max_h:
            height = max_h
            width = height * w / h
        b64 = base64.b64encode(data).decode()
        return (f'<draw:frame draw:name="{self.uid("img")}" text:anchor-type="as-char" svg:width="{width:.3f}in" svg:height="{height:.3f}in">'
                f'<draw:image><office:binary-data>{b64}</office:binary-data></draw:image></draw:frame>')

    def image(self, path, caption, a):
        a = a or {"classes": set()}
        pct = fnum(str(a.get("width", "70")).rstrip("%"), 70)
        frame = self.image_frame(path, self.content_w * pct / 100.0, self.ph * 0.55)
        al = "Figure"
        if "left" in a["classes"]:
            al = self.derived("paragraph", "Figure", 'fo:text-align="start"')
        elif "right" in a["classes"]:
            al = self.derived("paragraph", "Figure", 'fo:text-align="end"')
        self.out.append(f'<text:p text:style-name="{self.pstyle(al)}">{frame}</text:p>')
        if caption:
            self.out.append(f'<text:p text:style-name="Caption">{inline(caption)}</text:p>')

    def code(self, lines):
        for i, l in enumerate(lines or [""]):
            st = "CodeFirst" if i == 0 else ("CodeLast" if i == len(lines) - 1 else "CodeMid")
            if len(lines) == 1:
                st = "CodeOnly"
            t = esc(l.replace("\t", "    "))
            t = re.sub(r"^( +)", lambda m: f'<text:s text:c="{len(m.group(1))}"/>', t)
            t = re.sub(r"  +", lambda m: " " + f'<text:s text:c="{len(m.group(0)) - 1}"/>', t)
            self.out.append(f'<text:p text:style-name="{self.pstyle(st)}">{t}</text:p>')

    def section_start(self, ncols):
        ncols = max(1, min(int(ncols), 4))
        name = self.uid("Sect")
        self.auto.append(f'<style:style style:name="{name}" style:family="section"><style:section-properties text:dont-balance-text-columns="false">'
                         f'<style:columns fo:column-count="{ncols}" fo:column-gap="0.3in"/></style:section-properties></style:style>')
        self.out.append(f'<text:section text:style-name="{name}" text:name="{name}">')
        self.saved_w = self.content_w
        self.in_section = True
        self.content_w = (self.content_w - 0.3 * (ncols - 1)) / ncols

    def section_end(self):
        self.out.append("</text:section>")
        self.in_section = False
        self.content_w = getattr(self, "saved_w", self.content_w)

    # ---- styles and assembly
    def styles(self):
        a, d, t, r = self.accent, self.dark, self.tint, self.rule
        bf, hf, mf = self.body_font, self.head_font, self.mono_font
        cw = self.content_w
        P = self.pt
        face = "".join(f'<style:font-face style:name="{esc(f)}" svg:font-family="&apos;{esc(f)}&apos;"/>' for f in sorted(self.fonts))
        just = ' fo:text-align="justify"' if self.justify else ""

        def ps(name, display, props="", text="", parent="Body", extra=""):
            par = f' style:parent-style-name="{parent}"' if parent else ""
            return (f'<style:style style:name="{name}" style:display-name="{display}" style:family="paragraph"{par}{extra}>'
                    f'<style:paragraph-properties {props}/><style:text-properties {text}/></style:style>')

        def cs(name, props):
            return f'<style:style style:name="{name}" style:family="table-cell"><style:table-cell-properties {props}/></style:style>'

        pad = 'fo:padding-left="0.08in" fo:padding-right="0.08in" fo:padding-top="0.045in" fo:padding-bottom="0.045in"'
        level_tpl = ('<style:list-level-properties text:list-level-position-and-space-mode="label-alignment">'
                     '<style:list-level-label-alignment text:label-followed-by="listtab" text:list-tab-stop-position="{m}in" '
                     'fo:text-indent="-0.2in" fo:margin-left="{m}in"/></style:list-level-properties>')
        bullets = "".join(
            f'<text:list-level-style-bullet text:level="{lv}" text:bullet-char="{ch}">{level_tpl.format(m=0.28 + 0.25 * (lv - 1))}'
            f'<style:text-properties fo:color="{a}" style:font-name="DejaVu Sans"/></text:list-level-style-bullet>'
            for lv, ch in zip(range(1, 6), "•◦▪•◦"))
        checks = "".join(
            f'<text:list-level-style-bullet text:level="{lv}" text:bullet-char=" ">'
            f'<style:list-level-properties text:list-level-position-and-space-mode="label-alignment">'
            f'<style:list-level-label-alignment text:label-followed-by="nothing" fo:text-indent="0in" fo:margin-left="{0.1 + 0.25 * (lv - 1)}in"/>'
            f'</style:list-level-properties></text:list-level-style-bullet>' for lv in range(1, 6))
        numbers = "".join(
            f'<text:list-level-style-number text:level="{lv}" style:num-suffix="." style:num-format="{fmt}">{level_tpl.format(m=0.3 + 0.25 * (lv - 1))}'
            f'<style:text-properties fo:color="{a}" fo:font-weight="bold"/></text:list-level-style-number>'
            for lv, fmt in zip(range(1, 6), ["1", "a", "i", "1", "a"]))
        toc_tabs = f'<style:tab-stops><style:tab-stop style:position="{cw:.3f}in" style:type="right" style:leader-style="dotted" style:leader-text="."/></style:tab-stops>'

        styles = f"""
<office:font-face-decls>{face}</office:font-face-decls>
<office:styles>
 <style:default-style style:family="paragraph"><style:paragraph-properties fo:hyphenation-ladder-count="no-limit" style:writing-mode="lr-tb"/>
  <style:text-properties style:font-name="{esc(bf)}" fo:font-size="{self.size}pt" fo:language="en" fo:country="US" fo:hyphenate="false"/></style:default-style>
 <style:default-style style:family="table"><style:table-properties table:border-model="collapsing"/></style:default-style>
 {ps("Standard", "Default Paragraph Style", 'fo:line-height="128%"', f'style:font-name="{esc(bf)}" fo:font-size="{self.size}pt" fo:color="#222222"', parent=None)}
 {ps("Body", "Body Text", f'fo:margin-top="0in" fo:margin-bottom="{0.075 * self.size / 10.5:.3f}in" fo:line-height="{self.line}%" fo:orphans="2" fo:widows="2"{just}', "", parent="Standard")}
 {ps("H1", "Heading 1", f'fo:margin-top="0.26in" fo:margin-bottom="0.09in" fo:keep-with-next="always" fo:padding-bottom="0.03in" fo:border-bottom="1.1pt solid {a}" fo:line-height="115%" fo:text-align="start"', f'style:font-name="{esc(hf)}" fo:font-size="{P(16)}pt" fo:font-weight="bold" fo:color="{a}"', extra=' style:default-outline-level="1"')}
 {ps("H2", "Heading 2", 'fo:margin-top="0.18in" fo:margin-bottom="0.06in" fo:keep-with-next="always" fo:line-height="115%" fo:text-align="start"', f'style:font-name="{esc(hf)}" fo:font-size="{P(12.5)}pt" fo:font-weight="bold" fo:color="{d}"', extra=' style:default-outline-level="2"')}
 {ps("H3", "Heading 3", 'fo:margin-top="0.12in" fo:margin-bottom="0.04in" fo:keep-with-next="always" fo:text-align="start"', f'style:font-name="{esc(hf)}" fo:font-size="{P(11)}pt" fo:font-weight="bold" fo:color="#333333"', extra=' style:default-outline-level="3"')}
 {ps("ListPara", "List Paragraph", f'fo:margin-bottom="0.035in" fo:line-height="{max(self.line - 4, 100)}%"')}
 {ps("ListPlain", "Checklist Item", f'fo:margin-bottom="0.035in" fo:line-height="{max(self.line - 4, 100)}%"')}
 {ps("TC", "Table Contents", 'fo:margin-top="0in" fo:margin-bottom="0in" fo:line-height="120%" fo:text-align="start"', f'fo:font-size="{P(9.5)}pt"')}
 {ps("TCc", "Table Contents Centered", 'fo:text-align="center"', "", parent="TC")}
 {ps("TCr", "Table Contents Right", 'fo:text-align="end"', "", parent="TC")}
 {ps("TH", "Table Heading", "", 'fo:font-weight="bold" fo:color="#FFFFFF"', parent="TC")}
 {ps("THc", "Table Heading Centered", 'fo:text-align="center"', "", parent="TH")}
 {ps("THr", "Table Heading Right", 'fo:text-align="end"', "", parent="TH")}
 {ps("InfoKey", "Info Key", "", f'fo:font-size="{P(8.5)}pt" fo:font-weight="bold" fo:color="{d}" fo:text-transform="uppercase" fo:letter-spacing="0.02em"', parent="TC")}
 {ps("CallBody", "Callout Body", 'fo:margin-bottom="0.03in"', f'fo:font-size="{P(10)}pt"', parent="TC")}
 {ps("StatValue", "Stat Value", 'fo:text-align="center" fo:margin-top="0.06in"', f'style:font-name="{esc(hf)}" fo:font-size="{P(20)}pt" fo:font-weight="bold" fo:color="{a}"', parent="TC")}
 {ps("StatLabel", "Stat Label", 'fo:text-align="center" fo:margin-top="0.02in" fo:margin-bottom="0.05in"', f'fo:font-size="{P(8.5)}pt" fo:color="#555555" fo:text-transform="uppercase" fo:letter-spacing="0.03em"', parent="TC")}
 {ps("SignLabel", "Signature Label", "", f'fo:font-size="{P(8.5)}pt" fo:color="#555555"', parent="TC")}
 {ps("BannerTitle", "Banner Title", 'fo:line-height="110%" fo:margin-top="0.14in" fo:margin-left="0.16in" fo:margin-right="0.16in"', f'style:font-name="{esc(hf)}" fo:font-size="{P(22)}pt" fo:font-weight="bold" fo:color="#FFFFFF"', parent="TC")}
 {ps("BannerSub", "Banner Subtitle", 'fo:margin-top="0.04in" fo:margin-left="0.16in" fo:margin-right="0.16in"', f'style:font-name="{esc(hf)}" fo:font-size="{P(12.5)}pt" fo:color="#FFFFFF"', parent="TC")}
 {ps("BannerPad", "Banner Padding", 'fo:margin="0in" fo:line-height="100%"', 'fo:font-size="8pt"', parent="TC")}
 {ps("BannerMeta", "Banner Meta", 'fo:margin-top="0.08in" fo:margin-left="0.16in" fo:margin-right="0.16in"', f'fo:font-size="{P(9)}pt" fo:color="{t}"', parent="TC")}
 {ps("MinTitle", "Title", 'fo:margin-top="0.05in" fo:margin-bottom="0.02in" fo:line-height="110%" fo:text-align="start"', f'style:font-name="{esc(hf)}" fo:font-size="{P(24)}pt" fo:font-weight="bold" fo:color="{a}"')}
 {ps("MinSub", "Subtitle", 'fo:margin-bottom="0.02in" fo:text-align="start"', f'style:font-name="{esc(hf)}" fo:font-size="{P(13)}pt" fo:color="{d}"')}
 {ps("MinMeta", "Title Meta", 'fo:margin-bottom="0.02in" fo:text-align="start"', f'fo:font-size="{P(9)}pt" fo:color="#666666"')}
 {ps("MinRule", "Title Rule", f'fo:margin-top="0.04in" fo:margin-bottom="0.16in" fo:border-bottom="2pt solid {a}" fo:padding="0in" fo:line-height="100%"', 'fo:font-size="2pt"')}
 {ps("TocTitle", "Contents Heading", 'fo:margin-top="0.04in" fo:margin-bottom="0.06in" fo:keep-with-next="always"', f'style:font-name="{esc(hf)}" fo:font-size="{P(12.5)}pt" fo:font-weight="bold" fo:color="{d}"')}
 <style:style style:name="Toc1" style:display-name="Contents 1" style:family="paragraph" style:parent-style-name="Body"><style:paragraph-properties fo:margin-bottom="0.03in" fo:text-align="start">{toc_tabs}</style:paragraph-properties><style:text-properties fo:font-weight="bold"/></style:style>
 <style:style style:name="Toc2" style:display-name="Contents 2" style:family="paragraph" style:parent-style-name="Body"><style:paragraph-properties fo:margin-left="0.25in" fo:margin-bottom="0.02in" fo:text-align="start">{toc_tabs}</style:paragraph-properties></style:style>
 {ps("Quote", "Quotations", f'fo:margin-left="0.2in" fo:padding-left="0.12in" fo:border-left="2pt solid {r}" fo:margin-bottom="0.08in"', 'fo:font-style="italic" fo:color="#444444"')}
 {ps("Spacer", "Table Spacer", 'fo:margin-top="0in" fo:margin-bottom="0in" fo:line-height="100%"', 'fo:font-size="7pt"', parent="Standard")}
 {ps("SpacerL", "Table Spacer Large", 'fo:margin-top="0in" fo:margin-bottom="0in" fo:line-height="100%"', 'fo:font-size="11pt"', parent="Standard")}
 {ps("Rule", "Divider", f'fo:margin-top="0.04in" fo:margin-bottom="0.12in" fo:border-bottom="0.75pt solid {r}" fo:padding="0in"', 'fo:font-size="2pt"')}
 {ps("Figure", "Figure", 'fo:text-align="center" fo:margin-top="0.06in" fo:margin-bottom="0.04in"', "")}
 {ps("Caption", "Caption", 'fo:text-align="center" fo:margin-bottom="0.12in"', f'fo:font-size="{P(9)}pt" fo:font-style="italic" fo:color="#555555"')}
 {ps("CodeMid", "Code", f'fo:margin="0in" fo:margin-left="0in" fo:background-color="{t}" fo:padding-left="0.1in" fo:padding-right="0.1in" fo:line-height="118%"', f'style:font-name="{esc(mf)}" fo:font-size="{P(8.5)}pt" fo:color="#222222"', parent="Standard")}
 {ps("CodeFirst", "Code First", 'fo:padding-top="0.06in"', "", parent="CodeMid")}
 {ps("CodeLast", "Code Last", 'fo:padding-bottom="0.06in" fo:margin-bottom="0.1in"', "", parent="CodeMid")}
 {ps("CodeOnly", "Code Single", 'fo:padding-top="0.06in" fo:padding-bottom="0.06in" fo:margin-bottom="0.1in"', "", parent="CodeMid")}
 {ps("Header", "Header", 'fo:margin="0in"', f'fo:font-size="8.5pt" fo:color="#666666"', parent="Standard")}
 {ps("Footer", "Footer", 'fo:margin="0in"', f'fo:font-size="8.5pt" fo:color="#666666"', parent="Standard")}
 <style:style style:name="Strong" style:family="text"><style:text-properties fo:font-weight="bold"/></style:style>
 <style:style style:name="Em" style:family="text"><style:text-properties fo:font-style="italic"/></style:style>
 <style:style style:name="Strike" style:family="text"><style:text-properties style:text-line-through-style="solid"/></style:style>
 <style:style style:name="Mark" style:family="text"><style:text-properties fo:background-color="#FFF3A3"/></style:style>
 <style:style style:name="Code" style:family="text"><style:text-properties style:font-name="{esc(mf)}" fo:font-size="90%" fo:background-color="{t}"/></style:style>
 <style:style style:name="Link" style:family="text"><style:text-properties fo:color="{a}" style:text-underline-style="solid" style:text-underline-width="auto" style:text-underline-color="font-color"/></style:style>
 <style:style style:name="TocLink" style:family="text"><style:text-properties fo:color="#222222"/></style:style>
 <style:style style:name="Box" style:family="text"><style:text-properties style:font-name="DejaVu Sans" fo:color="{a}" fo:font-size="{P(11)}pt"/></style:style>
 <text:list-style style:name="Bullets">{bullets}</text:list-style>
 <text:list-style style:name="Checks">{checks}</text:list-style>
 <text:list-style style:name="Numbers">{numbers}</text:list-style>
</office:styles>"""
        cells = [
            cs("cKey", f'fo:background-color="{t}" {pad} fo:border="0.5pt solid {r}"'),
            cs("cVal", f'fo:background-color="#FFFFFF" {pad} fo:border="0.5pt solid {r}"'),
            cs("cPlain", 'fo:padding="0in" fo:border="none"'),
            cs("cStat", f'fo:background-color="{t}" fo:padding-top="0.12in" fo:padding-bottom="0.1in" fo:padding-left="0.06in" fo:padding-right="0.06in" fo:border="none" fo:border-top="2.5pt solid {a}"'),
            cs("cSign", 'fo:padding-top="0.36in" fo:padding-bottom="0.02in" fo:border="none" fo:border-bottom="0.75pt solid #333333"'),
            cs("cBanner", f'fo:background-color="{a}" fo:padding-left="0.06in" fo:padding-right="0.06in" fo:padding-top="0.06in" fo:padding-bottom="0.06in" fo:border="none"'),
        ]
        fm = self.fm
        hdr, title, ftr = fm.get("header", ""), fm.get("title", ""), fm.get("footer", "")
        logo = ""
        if fm.get("logo"):
            try:
                logo = self.image_frame(fm["logo"], 1.6, 0.4) + " "
            except (OSError, ValueError) as e:
                warn(f"logo skipped: {e}")
        pagenum = fm.get("page_numbers", "yes").lower() not in ("no", "false", "off")
        pn = 'Page <text:page-number text:select-page="current">1</text:page-number> of <text:page-count>1</text:page-count>' if pagenum else ""
        tabs = f'<style:tab-stops><style:tab-stop style:position="{self.pw - 2 * self.margin:.3f}in" style:type="right"/></style:tab-stops>'
        header = (f'<style:header><text:p text:style-name="HdrP">{logo}{inline(hdr)}<text:tab/>{inline(title)}</text:p></style:header>'
                  if (hdr or title or logo) else "")
        footer = (f'<style:footer><text:p text:style-name="FtrP">{inline(ftr)}<text:tab/>{pn}</text:p></style:footer>'
                  if (ftr or pn) else "")
        mt = max(0.3, self.margin - 0.35)
        auto = f"""
<office:automatic-styles>
 <style:page-layout style:name="PL"><style:page-layout-properties fo:page-width="{self.pw}in" fo:page-height="{self.ph}in"
   style:print-orientation="{'landscape' if self.pw > self.ph else 'portrait'}" fo:margin-top="{mt:.2f}in" fo:margin-bottom="{max(0.3, mt - 0.05):.2f}in" fo:margin-left="{self.margin}in" fo:margin-right="{self.margin}in"/>
  <style:header-style><style:header-footer-properties fo:min-height="0in" fo:margin-bottom="0.22in"/></style:header-style>
  <style:footer-style><style:header-footer-properties fo:min-height="0in" fo:margin-top="0.22in"/></style:footer-style></style:page-layout>
 <style:style style:name="HdrP" style:family="paragraph" style:parent-style-name="Header"><style:paragraph-properties fo:padding-bottom="0.04in" fo:border-bottom="0.5pt solid {r}">{tabs}</style:paragraph-properties></style:style>
 <style:style style:name="FtrP" style:family="paragraph" style:parent-style-name="Footer"><style:paragraph-properties fo:padding-top="0.04in" fo:border-top="0.5pt solid {r}">{tabs}</style:paragraph-properties></style:style>
 {''.join(cells)}
 {''.join(self.auto)}
</office:automatic-styles>
<office:master-styles>
 <style:master-page style:name="Standard" style:page-layout-name="PL">{header}{footer}</style:master-page>
</office:master-styles>"""
        return styles + auto

    def xml(self):
        body = "\n".join(self.out).replace("\x00TOC\x00", self.toc_xml())
        styles = self.styles()  # after body: inline() in header/footer may add styles
        meta = f'<office:meta><dc:title>{esc(self.fm.get("title", ""))}</dc:title><meta:generator>mkdoc</meta:generator></office:meta>'
        return (f'<?xml version="1.0" encoding="UTF-8"?>\n<office:document {NS}>{meta}{styles}'
                f'<office:body><office:text>{body}</office:text></office:body></office:document>\n')


# ---------------------------------------------------------------- markdown parsing
def split_paras(lines):
    paras, cur = [], []
    for l in lines:
        if l.strip():
            cur.append(l.strip())
        elif cur:
            paras.append(" ".join(cur))
            cur = []
    if cur:
        paras.append(" ".join(cur))
    return paras


KNOWN_FM = {"title", "subtitle", "meta", "banner", "header", "footer", "page_numbers", "logo", "toc", "theme", "accent",
            "font", "body_font", "heading_font", "font_size", "line_spacing", "align", "margins", "paper", "orientation"}


def front_matter(lines):
    fm = {}
    if lines and lines[0].strip() == "---":
        for i in range(1, len(lines)):
            if lines[i].strip() == "---":
                for l in lines[1:i]:
                    if ":" in l:
                        k, _, v = l.partition(":")
                        k = k.strip().lower().replace("-", "_").replace(" ", "_")
                        v = re.sub(r"\s+#\s.*$", "", v).strip().strip('"').strip("'")
                        fm[k] = v
                        if k not in KNOWN_FM:
                            warn(f"unknown front matter key '{k}' (run --syntax to see the list)")
                return fm, lines[i + 1:]
    return fm, lines


LIST_RE = re.compile(r"^(\s*)([-*+]|\d+[.)])\s+(.*)$")
BLOCK_START = ("#", "|", ">", "```", "![", ":::")


def build(md):
    global DOC
    lines = md.replace("\r\n", "\n").split("\n")
    fm, lines = front_matter(lines)
    doc = DOC = Doc(fm)
    banner = fm.get("banner", "yes").lower()
    if fm.get("title") and banner not in ("no", "false", "off"):
        doc.banner("minimal" if banner == "minimal" else "yes")
    if fm.get("toc", "no").lower() in ("yes", "true", "on"):
        doc.toc_placeholder()
    i, n = 0, len(lines)
    section_open = False
    while i < n:
        line = lines[i]
        s = line.strip()
        if not s:
            i += 1
            continue
        if s in ("\\newpage", "\\pagebreak", "<!-- pagebreak -->"):
            doc.pending_break = True
            i += 1
            continue
        if s.startswith(":::"):
            spec = s[3:].strip()
            if not spec:
                if section_open:
                    doc.section_end()
                    section_open = False
            else:
                m = re.search(r"columns?\s*=\s*(\d)", spec)
                if m:
                    if section_open:
                        doc.section_end()
                    doc.section_start(m.group(1))
                    section_open = True
                else:
                    warn(f"line {i + 1}: unknown ::: block '{spec}' (only ::: columns=2 is supported)")
            i += 1
            continue
        m = re.match(r"^(#{1,6})\s+(.*?)\s*$", s)
        if m:
            doc.heading(min(len(m.group(1)), 3), re.sub(r"\s+#+$", "", m.group(2)))
            i += 1
            continue
        if re.fullmatch(r"(-{3,}|\*{3,}|_{3,})", s):
            doc.out.append(f'<text:p text:style-name="{doc.pstyle("Rule")}"/>')
            i += 1
            continue
        if s.startswith("```"):
            spec = s[3:].strip().split()
            kind = spec[0].lower() if spec else ""
            opts = dict(o.split("=", 1) for o in spec[1:] if "=" in o)
            j = i + 1
            block = []
            while j < n and not lines[j].strip().startswith("```"):
                block.append(lines[j])
                j += 1
            if j >= n:
                warn(f"line {i + 1}: ``` fence never closed")
            i = j + 1
            if kind == "info":
                doc.info(block, cols=int(fnum(opts.get("cols"), 4)))
            elif kind == "stats":
                doc.stats(block)
            elif kind in ("signatures", "signature"):
                doc.signatures(block)
            else:
                while block and not block[-1].strip():
                    block.pop()
                doc.code(block)
            continue
        if s.startswith("|"):
            block = []
            while i < n and lines[i].strip().startswith("|"):
                block.append(lines[i])
                i += 1
            opts = None
            if i < n and lines[i].strip().startswith("{") and lines[i].strip().endswith("}"):
                opts = parse_attrs(lines[i].strip()[1:-1])
                if opts is None:
                    warn(f"line {i + 1}: could not read table options {lines[i].strip()}")
                i += 1
            doc.md_table(block, opts)
            continue
        if s.startswith(">"):
            block = []
            while i < n and lines[i].strip().startswith(">"):
                block.append(re.sub(r"^\s*>\s?", "", lines[i]))
                i += 1
            m = re.match(r"^\[!(\w+)\]\s*(.*)$", block[0].strip())
            if m:
                doc.callout(m.group(1).upper(), m.group(2), block[1:])
            else:
                for p in split_paras(block):
                    doc.para(p, "Quote")
            continue
        m = re.match(r"^!\[([^\]]*)\]\(([^)]+)\)\s*(\{[^{}]*\})?\s*$", s)
        if m:
            a = parse_attrs(m.group(3)[1:-1]) if m.group(3) else None
            try:
                doc.image(m.group(2), m.group(1), a)
            except (OSError, ValueError) as e:
                warn(f"line {i + 1}: image skipped: {e}")
            i += 1
            continue
        if LIST_RE.match(line):
            items = []
            while i < n:
                lm = LIST_RE.match(lines[i])
                if lm:
                    ind = len(lm.group(1).replace("\t", "    "))
                    kind = "ol" if lm.group(2)[0].isdigit() else "ul"
                    text = lm.group(3)
                    cm = re.match(r"^\[([ xX])\]\s+(.*)$", text)
                    if cm:
                        kind, text = ("done" if cm.group(1) in "xX" else "todo"), cm.group(2)
                    items.append([ind, kind, text])
                    i += 1
                elif lines[i].strip() and lines[i].startswith((" ", "\t")) and items:
                    items[-1][2] += " " + lines[i].strip()  # wrapped continuation line
                    i += 1
                else:
                    break
            doc.bullets([tuple(x) for x in items])
            continue
        # paragraph: gather until blank line or another block starts
        para = [s]
        i += 1
        while i < n:
            t = lines[i].strip()
            if (not t or t.startswith(BLOCK_START) or LIST_RE.match(lines[i])
                    or re.fullmatch(r"(-{3,}|\*{3,}|_{3,})", t) or t in ("\\newpage", "\\pagebreak")):
                break
            para.append(t)
            i += 1
        doc.para(" ".join(para))
    if section_open:
        doc.section_end()
    return doc


# ---------------------------------------------------------------- conversion
FILTERS = {"odt": "odt", "docx": "docx:MS Word 2007 XML", "pdf": "pdf:writer_pdf_Export", "doc": "doc:MS Word 97"}


def soffice_convert(src, fmt, outdir):
    profile = os.path.join(tempfile.gettempdir(), f"mkdoc-lo-profile-{os.getuid()}")
    cmd = ["soffice", f"-env:UserInstallation=file://{profile}", "--headless", "--norestore", "--nologo",
           "--convert-to", FILTERS[fmt], "--outdir", outdir, src]
    r = subprocess.run(cmd, capture_output=True, text=True, timeout=180)
    out = os.path.join(outdir, os.path.splitext(os.path.basename(src))[0] + "." + fmt)
    if not os.path.exists(out):
        sys.exit(f"mkdoc: LibreOffice conversion to {fmt} failed.\n{r.stdout}\n{r.stderr}")
    return out


def main():
    ap = argparse.ArgumentParser(description="Markdown -> polished LibreOffice document")
    ap.add_argument("markdown", nargs="?")
    ap.add_argument("--out", help="output path: .odt .docx .pdf or .fodt (default: next to the .md, .odt)")
    ap.add_argument("--preview", action="store_true", help="also render PNG page images to look at")
    ap.add_argument("--open", action="store_true", help="open the result in LibreOffice on an empty workspace")
    ap.add_argument("--syntax", action="store_true", help="print the supported Markdown and exit")
    a = ap.parse_args()
    if a.syntax or not a.markdown:
        print(SYNTAX)
        return
    md_path = os.path.expanduser(a.markdown)
    with open(md_path, encoding="utf-8") as f:
        doc = build(f.read())
    out = os.path.abspath(os.path.expanduser(a.out or os.path.splitext(md_path)[0] + ".odt"))
    fmt = os.path.splitext(out)[1].lower().lstrip(".")
    if fmt not in FILTERS and fmt != "fodt":
        sys.exit(f"mkdoc: unsupported output type .{fmt} (use .odt .docx .pdf .fodt)")
    os.makedirs(os.path.dirname(out), exist_ok=True)
    for old in glob.glob(os.path.join(tempfile.gettempdir(), "mkdoc-*")):
        if "-lo-profile-" not in old and time.time() - os.path.getmtime(old) > 86400:
            shutil.rmtree(old, ignore_errors=True)
    work = tempfile.mkdtemp(prefix="mkdoc-")
    stem = re.sub(r"[^\w.-]+", "_", os.path.splitext(os.path.basename(out))[0]) or "document"
    fodt = os.path.join(work, stem + ".fodt")
    with open(fodt, "w", encoding="utf-8") as f:
        f.write(doc.xml())
    if fmt == "fodt":
        shutil.copy(fodt, out)
    else:
        shutil.move(soffice_convert(fodt, fmt, work), out)
    print(f"saved: {out}")
    if a.preview:
        pdf = out if fmt == "pdf" else soffice_convert(fodt, "pdf", work)
        prefix = os.path.join(work, "page")
        subprocess.run(["pdftoppm", "-png", "-r", "70", pdf, prefix], check=True)
        pages = sorted(p for p in os.listdir(work) if p.startswith("page") and p.endswith(".png"))
        print(f"pages: {len(pages)}")
        for p in pages:
            print(f"preview: {os.path.join(work, p)}")
    for w in WARNINGS:
        print(f"warning: {w}")
    if a.open:
        open_in_libreoffice(out)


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
