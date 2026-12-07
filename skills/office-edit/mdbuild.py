"""mdbuild: write Markdown into a .docx template, keeping the template's header, footer,
margins, logo and styles. Used by `docedit.py build`. Same Markdown as mkdoc.py."""
import copy, importlib.util, os, re

import docx
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor
from docx.text.paragraph import Paragraph

_here = os.path.dirname(os.path.realpath(__file__))
_spec = importlib.util.spec_from_file_location("mkdoc", os.path.join(_here, "..", "libreoffice-docs", "mkdoc.py"))
mk = importlib.util.module_from_spec(_spec)
_spec.loader.exec_module(mk)
WARN = mk.WARNINGS
parse_attrs, split_attrs, color, mix, split_paras = mk.parse_attrs, mk.split_attrs, mk.color, mk.mix, mk.split_paras

ALIGN = {"center": WD_ALIGN_PARAGRAPH.CENTER, "right": WD_ALIGN_PARAGRAPH.RIGHT,
         "justify": WD_ALIGN_PARAGRAPH.JUSTIFY, "left": WD_ALIGN_PARAGRAPH.LEFT}
INLINE = re.compile(
    r"`([^`]+)`"                                   # 1 code
    r"|\[([^\]]+)\]\{([^{}]+)\}"                   # 2,3 span with attributes
    r"|\[([^\]]+)\]\(([^)\s]+)\)"                  # 4,5 link
    r"|\*\*(.+?)\*\*|__(.+?)__"                    # 6,7 bold
    r"|~~(.+?)~~"                                  # 8 strike
    r"|==(.+?)=="                                  # 9 highlight
    r"|(?<![\w*])\*(?!\s)(.+?)(?<!\s)\*(?![\w*])"  # 10 italic
    r"|(?<![\w_])_(?!\s)(.+?)(?<!\s)_(?![\w_])"    # 11 italic
    r"|(<br\s*/?>)")                               # 12 line break


def hexrgb(h):
    return RGBColor.from_string(h.lstrip("#").upper())


def el(tag, **attrs):
    e = OxmlElement(tag)
    for k, v in attrs.items():
        e.set(qn(k), str(v))
    return e


def shade(tcpr_or_ppr, fill):
    for old in tcpr_or_ppr.findall(qn("w:shd")):
        tcpr_or_ppr.remove(old)
    tcpr_or_ppr.append(el("w:shd", **{"w:val": "clear", "w:color": "auto", "w:fill": fill.lstrip("#")}))


def cell_borders(cell, **sides):
    """sides: top/left/bottom/right = (size_eighths, hex) or None for no border."""
    tcpr = cell._tc.get_or_add_tcPr()
    b = tcpr.find(qn("w:tcBorders"))
    if b is None:
        b = el("w:tcBorders")
        tcpr.append(b)
    for side in ("top", "left", "bottom", "right"):
        if side not in sides:
            continue
        for old in b.findall(qn(f"w:{side}")):
            b.remove(old)
        v = sides[side]
        if v is None:
            b.append(el(f"w:{side}", **{"w:val": "nil"}))
        else:
            b.append(el(f"w:{side}", **{"w:val": "single", "w:sz": v[0], "w:space": 0, "w:color": v[1].lstrip("#")}))


def cell_margins(table, top=50, bottom=50, left=100, right=100):
    tblpr = table._tbl.tblPr
    m = el("w:tblCellMar")
    for side, v in (("top", top), ("left", left), ("bottom", bottom), ("right", right)):
        m.append(el(f"w:{side}", **{"w:w": v, "w:type": "dxa"}))
    tblpr.append(m)


def para_border(par, side, size, hexcol, space=1):
    ppr = par._p.get_or_add_pPr()
    b = ppr.find(qn("w:pBdr"))
    if b is None:
        b = el("w:pBdr")
        ppr.append(b)
    b.append(el(f"w:{side}", **{"w:val": "single", "w:sz": size, "w:space": space, "w:color": hexcol.lstrip("#")}))


def set_run_font(run, name):
    rpr = run._r.get_or_add_rPr()
    f = rpr.find(qn("w:rFonts"))
    if f is None:
        f = el("w:rFonts")
        rpr.insert(0, f)
    for k in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        f.set(qn(k), name)


class Builder:
    def __init__(self, doc, accent=None):
        self.doc = doc
        self.base_font, self.base_size, self.base_color = self.detect_base()
        self.accent = accent or self.detect_accent() or "#1F3A68"
        self.dark = mix(self.accent, "#000000", 0.3)
        self.tint = mix(self.accent, "#FFFFFF", 0.9)
        self.rule_color = mix(self.accent, "#FFFFFF", 0.65)
        sec = doc.sections[0]
        self.content_w = (sec.page_width - sec.left_margin - sec.right_margin) / 914400  # inches
        self.ensure_styles()
        self.pending_break = False
        self.cur_w = self.content_w

    # ---- reading the template
    def detect_base(self):
        """Font, size and colour of the template's own body text (direct formatting wins over Normal)."""
        font, size, col = None, None, None
        for p in self.doc.paragraphs:
            for r in p.runs:
                if r.text.strip():
                    font = r.font.name
                    size = r.font.size.pt if r.font.size else None
                    col = str(r.font.color.rgb) if (r.font.color is not None and r.font.color.type is not None and r.font.color.rgb is not None) else None
                    break
            if font or size:
                break
        normal = self.doc.styles["Normal"]
        font = font or normal.font.name or "Calibri"
        size = size or (normal.font.size.pt if normal.font.size else 11)
        return font, size, ("#" + col if col and col not in ("000000", "auto") else None)

    def detect_accent(self):
        """Most used strong colour in the header/footer shapes (the letterhead's brand colour)."""
        counts = {}
        sec = self.doc.sections[0]
        for part in (sec.header, sec.footer):
            try:
                xml = part._element.xml
            except Exception:
                continue
            for c in re.findall(r'(?:srgbClr val|w:fill)="([0-9A-Fa-f]{6})"', xml):
                c = c.upper()
                r, g, b = (int(c[i:i + 2], 16) for i in (0, 2, 4))
                lum = 0.299 * r + 0.587 * g + 0.114 * b
                if 20 < lum < 200:
                    counts[c] = counts.get(c, 0) + 1
        return ("#" + max(counts, key=counts.get)) if counts else None

    def ensure_styles(self):
        st = self.doc.styles
        names = {s.name for s in st}

        def make(name, size, bold=True, col=None, before=0, after=4, base="Normal"):
            if name in names:
                return
            s = st.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
            s.base_style = st[base]
            s.font.name = self.base_font
            s.font.size = Pt(size)
            s.font.bold = bold
            if col:
                s.font.color.rgb = hexrgb(col)
            pf = s.paragraph_format
            pf.space_before, pf.space_after, pf.keep_with_next = Pt(before), Pt(after), True
            s.quick_style = True
            names.add(name)

        b = self.base_size
        make("Title", b * 2, True, self.accent, 0, 2)
        make("Subtitle", b * 1.2, False, self.dark, 0, 2)
        make("Heading 1", b * 1.4, True, self.accent, 14, 5)
        make("Heading 2", b * 1.15, True, self.accent, 10, 4)
        make("Heading 3", b * 1.02, True, "#333333", 8, 3)
        for i in (1, 2, 3):  # outline levels so they show in the navigator / TOC
            s = st[f"Heading {i}"]
            ppr = s._element.get_or_add_pPr()
            if ppr.find(qn("w:outlineLvl")) is None:
                ppr.append(el("w:outlineLvl", **{"w:val": i - 1}))

    # ---- inline text
    def runs(self, text, fmt):
        text = re.sub(r"(<br\s*/?>)\s+", r"\1", text)
        out, pos = [], 0
        for m in INLINE.finditer(text):
            if m.start() > pos:
                out.append((text[pos:m.start()], fmt))
            g = m.groups()
            if g[0] is not None:
                out.append((g[0], {**fmt, "code": True}))
            elif g[1] is not None:
                a = parse_attrs(g[2])
                if a is None:
                    out.append((m.group(0), fmt))
                else:
                    f2 = {**fmt}
                    f2.update({k: v for k, v in a.items() if k != "classes"})
                    for c in a["classes"]:
                        f2[c] = True
                    out += self.runs(g[1], f2)
            elif g[3] is not None:
                out += [(t, {**f, "link": g[4]}) for t, f in self.runs(g[3], fmt)]
            elif g[5] is not None or g[6] is not None:
                out += self.runs(g[5] if g[5] is not None else g[6], {**fmt, "bold": True})
            elif g[7] is not None:
                out += self.runs(g[7], {**fmt, "strike": True})
            elif g[8] is not None:
                out += self.runs(g[8], {**fmt, "bg": "yellow"})
            elif g[9] is not None or g[10] is not None:
                out += self.runs(g[9] if g[9] is not None else g[10], {**fmt, "italic": True})
            else:
                out.append(("", {**fmt, "br": True}))
            pos = m.end()
        if pos < len(text):
            out.append((text[pos:], fmt))
        return out

    def write(self, par, text, fmt=None, base=True):
        """Append Markdown inline text to a paragraph. base=False leaves font/size to the paragraph style."""
        fmt = fmt or {}
        for t, f in self.runs(text, fmt):
            if f.get("br"):
                par.add_run().add_break()
                continue
            r = par.add_run(t)
            if base and not f.get("code"):
                set_run_font(r, self.base_font)
                r.font.size = Pt(self.base_size)
                if self.base_color:
                    r.font.color.rgb = hexrgb(self.base_color)
            if f.get("font"):
                set_run_font(r, f["font"].replace("_", " "))
            if f.get("code"):
                set_run_font(r, "Courier New")
                r.font.size = Pt(self.base_size * 0.9)
                shade(r._r.get_or_add_rPr(), self.tint)
            if f.get("bold"):
                r.bold = True
            if f.get("italic"):
                r.italic = True
            if f.get("underline"):
                r.underline = True
            if f.get("strike"):
                r.font.strike = True
            if f.get("caps") or f.get("uppercase"):
                r.font.all_caps = True
            if f.get("size"):
                try:
                    r.font.size = Pt(float(f["size"]))
                except ValueError:
                    pass
            elif f.get("small"):
                r.font.size = Pt(self.base_size * 0.85)
            elif f.get("large"):
                r.font.size = Pt(self.base_size * 1.25)
            if f.get("color"):
                c = color(f["color"])
                if c:
                    r.font.color.rgb = hexrgb(c)
            if f.get("bg"):
                c = color(f["bg"], light=True)
                if c:
                    shade(r._r.get_or_add_rPr(), c)
            if f.get("link"):
                r.font.color.rgb = hexrgb(self.accent)
                r.underline = True
                rid = par.part.relate_to(f["link"], RT.HYPERLINK, is_external=True)
                h = el("w:hyperlink", **{"r:id": rid})
                r._r.addprevious(h)
                h.append(r._r)

    # ---- paragraphs
    def para(self, text="", style=None, attrs=None, base=True, space_after=6, line=1.15):
        p = self.doc.add_paragraph(style=style)
        pf = p.paragraph_format
        if style is None:
            pf.space_after = Pt(space_after)
            pf.space_before = Pt(0)
            pf.line_spacing = line
        if self.pending_break:
            pf.page_break_before = True
            self.pending_break = False
        fmt = {}
        if attrs:
            for c in attrs["classes"]:
                if c in ALIGN:
                    p.alignment = ALIGN[c]
                else:
                    fmt[c] = True
            for k in ("color", "size", "font"):
                if attrs.get(k):
                    fmt[k] = attrs[k]
            if attrs.get("bg"):
                c = color(attrs["bg"], light=True)
                if c:
                    shade(p._p.get_or_add_pPr(), c)
            if attrs.get("indent"):
                try:
                    pf.left_indent = Inches(float(attrs["indent"]))
                except ValueError:
                    pass
        if text:
            self.write(p, text, fmt, base)
        return p

    def heading(self, level, text):
        text, a = split_attrs(text)
        p = self.para(None, style=f"Heading {level}", attrs=a, base=False)
        self.write(p, text, {k: v for k, v in (a or {}).items() if k in ("color", "size", "font")}, base=False)
        return p

    def bullets(self, items):
        counters = {}
        for ind, kind, t in items:
            level = min(ind // 2, 4)
            for k in list(counters):
                if k > level:
                    del counters[k]
            t, a = split_attrs(t)
            p = self.para(None, attrs=a, space_after=2)
            left = 0.3 + 0.25 * level
            p.paragraph_format.left_indent = Inches(left)
            p.paragraph_format.first_line_indent = Inches(-0.2)
            p.paragraph_format.tab_stops.add_tab_stop(Inches(left))
            if kind == "ol":
                counters[level] = counters.get(level, 0) + 1
                mark = f"{counters[level]}."
            elif kind == "todo":
                mark = "☐"
            elif kind == "done":
                mark = "☑"
            else:
                mark = "•◦▪•◦"[level]
            r = p.add_run(mark + "\t")
            set_run_font(r, self.base_font if kind == "ol" else "DejaVu Sans")
            r.font.size = Pt(self.base_size)
            r.font.color.rgb = hexrgb(self.accent)
            if kind == "ol":
                r.bold = True
            self.write(p, t)

    def spacer(self):
        p = self.doc.add_paragraph()
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.space_before = Pt(0)
        r = p.add_run()
        r.font.size = Pt(4)
        p.paragraph_format.line_spacing = 1.0
        ppr = p._p.get_or_add_pPr()
        rpr = ppr.find(qn("w:rPr"))
        if rpr is None:
            rpr = el("w:rPr")
            ppr.append(rpr)
        rpr.append(el("w:sz", **{"w:val": 8}))

    # ---- tables
    def new_table(self, rows, cols, widths):
        t = self.doc.add_table(rows=rows, cols=cols)
        t.alignment = WD_TABLE_ALIGNMENT.LEFT
        t.autofit = False
        tblpr = t._tbl.tblPr
        lay = el("w:tblLayout", **{"w:type": "fixed"})
        tblpr.append(lay)
        tw = sum(widths)
        for old in tblpr.findall(qn("w:tblW")):
            tblpr.remove(old)
        tblpr.append(el("w:tblW", **{"w:w": int(tw * 1440), "w:type": "dxa"}))
        grid = t._tbl.tblGrid
        for gc, w in zip(grid.findall(qn("w:gridCol")), widths):
            gc.set(qn("w:w"), str(int(w * 1440)))
        for row in t.rows:
            for c, w in zip(row.cells, widths):
                c.width = Inches(w)
        if self.pending_break:
            first = t.rows[0].cells[0].paragraphs[0]
            first.paragraph_format.page_break_before = True
            self.pending_break = False
        return t

    def cell_text(self, cell, text, fmt=None, align=None, base_size=None):
        parts = re.split(r"<br\s*/?>", text) if text else [""]
        first = True
        for part in parts:
            p = cell.paragraphs[0] if first else cell.add_paragraph()
            first = False
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.space_before = Pt(0)
            if align:
                p.alignment = ALIGN[align]
            f = dict(fmt or {})
            if base_size and "size" not in f:
                f["size"] = str(base_size)
            self.write(p, part.strip(), f)

    def md_table(self, lines, opts=None):
        opts = opts or {"classes": set()}

        def cells(l):
            l = l.strip()
            l = l[1:] if l.startswith("|") else l
            l = l[:-1] if l.endswith("|") else l
            return [c.strip() for c in re.split(r"(?<!\\)\|", l)]

        head = cells(lines[0])
        n = len(head)
        aligns = ["left"] * n
        body = lines[1:]
        if body and re.fullmatch(r"[\s|:\-]+", body[0]):
            for i, spec in enumerate(cells(body[0])[:n]):
                if spec.startswith(":") and spec.endswith(":"):
                    aligns[i] = "center"
                elif spec.endswith(":"):
                    aligns[i] = "right"
            body = body[1:]
        rows = [(cells(l) + [""] * n)[:n] for l in body]
        plain = lambda v: split_attrs(v)[0]
        for i in range(n):
            vals = [plain(r[i]) for r in rows if plain(r[i])]
            if vals and aligns[i] == "left" and all(re.fullmatch(r"[$€£]?[-+]?[\d,.]+%?", v) for v in vals):
                aligns[i] = "right"
        widths = None
        if opts.get("widths"):
            try:
                ws = [float(x) for x in opts["widths"].split(",")]
                if len(ws) == n:
                    widths = [self.cur_w * w / sum(ws) for w in ws]
                else:
                    WARN.append(f"table widths= has {len(ws)} numbers but the table has {n} columns")
            except ValueError:
                WARN.append("table widths= must be numbers like 3,1,1")
        if not widths:
            lens = [max([len(plain(head[i]))] + [len(plain(r[i])) for r in rows]) for i in range(n)]
            wts = [min(max(x, 4), 40) for x in lens]
            widths = [self.cur_w * w / sum(wts) for w in wts]
        hcol = (color(opts["header"]) if opts.get("header") else None) or self.accent
        zebra = opts.get("zebra", "yes").lower() not in ("no", "off", "false")
        border = (color(opts["border"]) if opts.get("border") else None) or self.rule_color
        size = opts.get("size") or round(self.base_size * 0.9, 1)
        t = self.new_table(len(rows) + 1, n, widths)
        cell_margins(t, 40, 40, 100, 100)
        # repeat header row on each page
        trpr = t.rows[0]._tr.get_or_add_trPr()
        trpr.append(el("w:tblHeader"))
        for ri, vals in enumerate([head] + rows):
            row = t.rows[ri]
            rowbg = None
            for v in vals:
                _, a = split_attrs(v)
                if a and a.get("rowbg"):
                    rowbg = color(a["rowbg"], light=True)
            k = 0
            while k < n:
                text, a = split_attrs(vals[k])
                a = a or {"classes": set()}
                span = 1
                try:
                    span = max(1, min(int(float(a.get("span", 1))), n - k))
                except ValueError:
                    pass
                cell = row.cells[k]
                if span > 1:
                    cell = cell.merge(row.cells[k + span - 1])
                if ri == 0:
                    bg = hcol
                else:
                    bg = self.tint if (zebra and ri % 2 == 0) else "#FFFFFF"
                    bg = rowbg or bg
                if a.get("bg"):
                    bg = color(a["bg"], light=True) or bg
                shade(cell._tc.get_or_add_tcPr(), bg)
                bc = hcol if ri == 0 else border
                cell_borders(cell, top=(4, bc), bottom=(4, bc), left=(4, bc), right=(4, bc))
                fmt = {kk: vv for kk, vv in a.items() if kk in ("color", "size", "font")}
                for c in a["classes"]:
                    if c not in ALIGN:
                        fmt[c] = True
                al = next((c for c in a["classes"] if c in ALIGN), aligns[k])
                if ri == 0:
                    fmt["bold"] = True
                    fmt.setdefault("color", "#FFFFFF")
                self.cell_text(cell, text, fmt, al, size)
                k += span
        self.spacer()

    def box(self, inner_fn, fill, left=None, top=None):
        t = self.new_table(1, 1, [self.cur_w])
        cell_margins(t, 100, 100, 160, 160)
        c = t.rows[0].cells[0]
        shade(c._tc.get_or_add_tcPr(), fill)
        cell_borders(c, top=top, bottom=None, left=left, right=None)
        inner_fn(c)
        self.spacer()

    def callout(self, kind, title, body):
        cal = mk.CALLOUTS.get(kind, mk.CALLOUTS["NOTE"])
        col, tint = cal[0] or self.accent, cal[1] or self.tint
        title, a = split_attrs(title)
        if a and a.get("color"):
            col = color(a["color"]) or col
            tint = mix(col, "#FFFFFF", 0.9)

        def inner(c):
            p = c.paragraphs[0]
            p.paragraph_format.space_after = Pt(2)
            self.write(p, title or cal[2], {"bold": True, "color": col})
            for para in split_paras(body):
                q = c.add_paragraph()
                q.paragraph_format.space_after = Pt(2)
                self.write(q, para)
        self.box(inner, tint, left=(24, col))

    def info(self, lines, cols=4):
        pairs = [(k.strip(), v.strip()) for k, _, v in (l.partition(":") for l in lines if l.strip())]
        per = 2 if cols >= 4 else 1
        kw = 1.3 if per == 2 else 1.9
        widths = [kw, self.cur_w / per - kw] * per
        nrows = (len(pairs) + per - 1) // per
        t = self.new_table(nrows, 2 * per, widths)
        cell_margins(t, 40, 40, 100, 100)
        for i, (k, v) in enumerate(pairs):
            row, col = divmod(i, per)
            kc, vc = t.rows[row].cells[2 * col], t.rows[row].cells[2 * col + 1]
            shade(kc._tc.get_or_add_tcPr(), self.tint)
            for c in (kc, vc):
                cell_borders(c, top=(4, self.rule_color), bottom=(4, self.rule_color), left=(4, self.rule_color), right=(4, self.rule_color))
            self.cell_text(kc, k, {"bold": True, "color": self.dark, "caps": True}, None, round(self.base_size * 0.8, 1))
            self.cell_text(vc, v, {}, None, round(self.base_size * 0.9, 1))
        for i in range(len(pairs), nrows * per):
            row, col = divmod(i, per)
            for c in (t.rows[row].cells[2 * col], t.rows[row].cells[2 * col + 1]):
                cell_borders(c, top=(4, self.rule_color), bottom=(4, self.rule_color), left=(4, self.rule_color), right=(4, self.rule_color))
        self.spacer()

    def stats(self, lines):
        items = [(k.strip(), v.strip()) for k, _, v in (l.partition(":") for l in lines if l.strip())]
        if not items:
            return
        gap, n = 0.12, len(items)
        w = (self.cur_w - gap * (n - 1)) / n
        widths = []
        for i in range(n):
            widths += ([gap] if i else []) + [w]
        t = self.new_table(1, len(widths), widths)
        cell_margins(t, 120, 100, 60, 60)
        for i, (k, v) in enumerate(items):
            if i:
                g = t.rows[0].cells[2 * i - 1]
                cell_borders(g, top=None, bottom=None, left=None, right=None)
            c = t.rows[0].cells[2 * i]
            shade(c._tc.get_or_add_tcPr(), self.tint)
            cell_borders(c, top=(20, self.accent), bottom=None, left=None, right=None)
            p = c.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            self.write(p, v, {"bold": True, "color": self.accent, "size": str(round(self.base_size * 1.9))})
            q = c.add_paragraph()
            q.alignment = WD_ALIGN_PARAGRAPH.CENTER
            self.write(q, k, {"caps": True, "color": "#555555", "size": str(round(self.base_size * 0.78, 1))})
        self.spacer()

    def signatures(self, lines):
        names = [l.strip() for l in lines if l.strip()]
        widths = [self.cur_w - 2.2, 0.3, 1.9]
        t = self.new_table(2 * len(names), 3, widths)
        for i, nm in enumerate(names):
            top, bot = t.rows[2 * i], t.rows[2 * i + 1]
            top.height = Inches(0.45)
            for j, c in enumerate(top.cells):
                cell_borders(c, top=None, left=None, right=None, bottom=(6, "#333333") if j != 1 else None)
            for c in bot.cells:
                cell_borders(c, top=None, left=None, right=None, bottom=None)
            self.cell_text(bot.cells[0], nm, {"color": "#555555"}, None, round(self.base_size * 0.8, 1))
            self.cell_text(bot.cells[2], "Date", {"color": "#555555"}, None, round(self.base_size * 0.8, 1))
        self.spacer()

    def code(self, lines):
        for i, l in enumerate(lines or [""]):
            p = self.doc.add_paragraph()
            pf = p.paragraph_format
            pf.space_after = Pt(6 if i == len(lines) - 1 else 0)
            pf.space_before = Pt(0)
            pf.line_spacing = 1.0
            shade(p._p.get_or_add_pPr(), self.tint)
            r = p.add_run(l.replace("\t", "    ") or " ")
            set_run_font(r, "Courier New")
            r.font.size = Pt(self.base_size * 0.82)

    def image(self, path, caption, a):
        a = a or {"classes": set()}
        try:
            pct = float(str(a.get("width", "70")).rstrip("%"))
        except ValueError:
            pct = 70
        p = self.para(None)
        p.alignment = ALIGN.get(next((c for c in a["classes"] if c in ALIGN), "center"))
        p.add_run().add_picture(os.path.expanduser(path), width=Inches(self.cur_w * pct / 100))
        if caption:
            self.para(caption, attrs={"classes": {"center", "italic"}, "color": "#555555"})

    def rule(self):
        p = self.doc.add_paragraph()
        p.paragraph_format.space_after = Pt(8)
        para_border(p, "bottom", 6, self.rule_color)

    def front(self, fm):
        if fm.get("title"):
            self.write(self.para(None, style="Title", base=False), fm["title"], base=False)
        if fm.get("subtitle"):
            self.write(self.para(None, style="Subtitle", base=False), fm["subtitle"], base=False)
        if fm.get("meta"):
            self.para(fm["meta"], attrs={"classes": set(), "color": "#666666", "size": str(round(self.base_size * 0.85, 1))})
        if fm.get("title"):
            p = self.doc.add_paragraph()
            p.paragraph_format.space_after = Pt(10)
            para_border(p, "bottom", 12, self.accent)


def render(b, md):
    lines = md.replace("\r\n", "\n").split("\n")
    fm, lines = mk.front_matter(lines)
    b.front(fm)
    i, n = 0, len(lines)
    LIST_RE = mk.LIST_RE
    while i < n:
        line = lines[i]
        s = line.strip()
        if not s:
            i += 1
            continue
        if s in ("\\newpage", "\\pagebreak", "<!-- pagebreak -->"):
            b.pending_break = True
            i += 1
            continue
        if s.startswith(":::"):
            WARN.append(f"line {i + 1}: ::: columns blocks aren't supported in templates; text kept in one column")
            i += 1
            continue
        m = re.match(r"^(#{1,6})\s+(.*?)\s*$", s)
        if m:
            b.heading(min(len(m.group(1)), 3), re.sub(r"\s+#+$", "", m.group(2)))
            i += 1
            continue
        if re.fullmatch(r"(-{3,}|\*{3,}|_{3,})", s):
            b.rule()
            i += 1
            continue
        if s.startswith("```"):
            spec = s[3:].strip().split()
            kind = spec[0].lower() if spec else ""
            opts = dict(o.split("=", 1) for o in spec[1:] if "=" in o)
            j, block = i + 1, []
            while j < n and not lines[j].strip().startswith("```"):
                block.append(lines[j])
                j += 1
            i = j + 1
            if kind == "info":
                b.info(block, int(opts.get("cols", 4)))
            elif kind == "stats":
                b.stats(block)
            elif kind in ("signatures", "signature"):
                b.signatures(block)
            else:
                while block and not block[-1].strip():
                    block.pop()
                b.code(block)
            continue
        if s.startswith("|"):
            block = []
            while i < n and lines[i].strip().startswith("|"):
                block.append(lines[i])
                i += 1
            opts = None
            if i < n and lines[i].strip().startswith("{") and lines[i].strip().endswith("}"):
                opts = parse_attrs(lines[i].strip()[1:-1])
                i += 1
            b.md_table(block, opts)
            continue
        if s.startswith(">"):
            block = []
            while i < n and lines[i].strip().startswith(">"):
                block.append(re.sub(r"^\s*>\s?", "", lines[i]))
                i += 1
            m = re.match(r"^\[!(\w+)\]\s*(.*)$", block[0].strip())
            if m:
                b.callout(m.group(1).upper(), m.group(2), block[1:])
            else:
                for p in split_paras(block):
                    q = b.para(p, attrs={"classes": {"italic"}, "color": "#444444"})
                    q.paragraph_format.left_indent = Inches(0.3)
                    para_border(q, "left", 12, b.rule_color, 6)
            continue
        m = re.match(r"^!\[([^\]]*)\]\(([^)]+)\)\s*(\{[^{}]*\})?\s*$", s)
        if m:
            a = parse_attrs(m.group(3)[1:-1]) if m.group(3) else None
            try:
                b.image(m.group(2), m.group(1), a)
            except Exception as e:
                WARN.append(f"line {i + 1}: image skipped: {e}")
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
                    items[-1][2] += " " + lines[i].strip()
                    i += 1
                else:
                    break
            b.bullets(items)
            continue
        para = [s]
        i += 1
        while i < n:
            t = lines[i].strip()
            if (not t or t.startswith(mk.BLOCK_START) or LIST_RE.match(lines[i])
                    or re.fullmatch(r"(-{3,}|\*{3,}|_{3,})", t) or t in ("\\newpage", "\\pagebreak")):
                break
            para.append(t)
            i += 1
        text, a = split_attrs(" ".join(para))
        b.para(text, attrs=a)
    return fm


def build_into(doc, md, accent=None):
    """Write Markdown into an opened python-docx template. Returns (front_matter, where) ."""
    fm0, _ = mk.front_matter(md.replace("\r\n", "\n").split("\n"))
    if fm0.get("accent"):
        accent = color(fm0["accent"]) or accent
    b = Builder(doc, accent=accent)  # reads the template's body font before the sample text is removed
    body = doc.element.body
    sectpr = body.find(qn("w:sectPr"))
    marker = None
    for p in body.iter(qn("w:p")):
        if "{{body}}" in "".join(t.text or "" for t in p.iter(qn("w:t"))):
            marker = p
            break
    before = set(id(x) for x in body.iterchildren())
    keep_tail = []
    if marker is None:
        # no {{body}} marker: replace the template's sample body, but keep anything anchored to it (floating logos/shapes)
        for child in list(body.iterchildren()):
            if child is sectpr:
                continue
            anchors = child.findall(".//" + qn("wp:anchor"))
            if anchors:
                for r in list(child.iter(qn("w:r"))):
                    if r.find(".//" + qn("wp:anchor")) is None:
                        r.getparent().remove(r)
                continue
            body.remove(child)
        where = "replaced the template's sample text"
    else:
        where = "at the {{body}} marker"
        # move everything after the marker aside, render at the end, then put it back
        after = False
        for child in list(body.iterchildren()):
            if child is marker:
                after = True
                continue
            if after and child is not sectpr:
                keep_tail.append(child)
                body.remove(child)
        body.remove(marker)
    fm = render(b, md)
    for child in keep_tail:
        body.insert(list(body).index(sectpr), child)
    return fm, where, b
