#!/usr/bin/env python3
"""docedit: inspect and change an existing Word/LibreOffice document (.docx, .odt, .doc).

    python3 docedit.py inspect FILE                 numbered map of the document: start here
    python3 docedit.py replace FILE --find OLD --with NEW [--all]
    python3 docedit.py replace FILE --json values.json      {"{{name}}": "Maya", ...} fills a template
    python3 docedit.py set-cell FILE --table 0 --row 1 --col 2 --text "..."
    python3 docedit.py fill-table FILE --table 0 --csv rows.csv [--start-row 1]
    python3 docedit.py format FILE (--para 12 | --para 12-15 | --match "text") [--bold] [--italic] [--underline]
                       [--color red] [--highlight yellow] [--size 12] [--font "Arial"] [--align center]
    python3 docedit.py style FILE --name "Heading 1" [--font F] [--size 14] [--color navy] [--bold yes|no] [--apply-runs]
    python3 docedit.py insert FILE --after 12 --text "New paragraph" [--style "List Bullet"]   (--before 0 for the top)
    python3 docedit.py delete FILE --para 12[-14]
    python3 docedit.py page FILE [--margins 1] [--orientation landscape|portrait] [--paper letter|a4]
    python3 docedit.py preview FILE                 PNG of every page, to look at

Every change saves over FILE (or to --out NEW_FILE) after copying the original to
~/.cache/docedit/backups/. .odt and .doc files are converted through .docx and back.
"""
import argparse, csv, json, os, re, shutil, subprocess, sys, tempfile, time, copy

try:
    import docx
    from docx.enum.section import WD_ORIENT
    from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_COLOR_INDEX
    from docx.oxml.ns import qn
    from docx.shared import Pt, RGBColor, Inches
    from docx.text.paragraph import Paragraph
    from docx.table import Table
except ImportError:
    sys.exit("docedit: python-docx is not installed. Install it (Arch: sudo pacman -S python-docx; elsewhere: pip install --user python-docx)")

COLORS = {"red": "B3261E", "orange": "C25E00", "amber": "A65E00", "yellow": "9A7B00", "green": "2E7D4F",
          "teal": "1F6E6B", "blue": "1F5FAD", "navy": "1F3A68", "purple": "6B2F6B", "pink": "B0306A",
          "brown": "6D4C41", "gray": "555555", "grey": "555555", "black": "000000", "white": "FFFFFF",
          "crimson": "9B2335", "forest": "2E6B3A", "slate": "3E4C5E", "plum": "6B2F6B", "gold": "A67C00"}
HIGHLIGHTS = {"yellow": WD_COLOR_INDEX.YELLOW, "green": WD_COLOR_INDEX.BRIGHT_GREEN, "blue": WD_COLOR_INDEX.TURQUOISE,
              "pink": WD_COLOR_INDEX.PINK, "red": WD_COLOR_INDEX.RED, "gray": WD_COLOR_INDEX.GRAY_25,
              "grey": WD_COLOR_INDEX.GRAY_25, "none": None}
ALIGN = {"left": WD_ALIGN_PARAGRAPH.LEFT, "center": WD_ALIGN_PARAGRAPH.CENTER, "centre": WD_ALIGN_PARAGRAPH.CENTER,
         "right": WD_ALIGN_PARAGRAPH.RIGHT, "justify": WD_ALIGN_PARAGRAPH.JUSTIFY}
PROFILE = os.path.join(tempfile.gettempdir(), f"mkdoc-lo-profile-{os.getuid()}")


def die(msg):
    sys.exit(f"docedit: {msg}")


def rgb(v):
    v = v.strip().lower()
    if v in COLORS:
        return RGBColor.from_string(COLORS[v])
    if re.fullmatch(r"#?[0-9a-f]{6}", v):
        return RGBColor.from_string(v.lstrip("#").upper())
    die(f"unknown colour '{v}': use a hex code like #1F3A68 or one of {', '.join(COLORS)}")


def soffice(src, fmt, outdir):
    r = subprocess.run(["soffice", f"-env:UserInstallation=file://{PROFILE}", "--headless", "--norestore",
                        "--convert-to", fmt, "--outdir", outdir, src], capture_output=True, text=True, timeout=180)
    out = os.path.join(outdir, os.path.splitext(os.path.basename(src))[0] + "." + fmt.split(":")[0])
    if not os.path.exists(out):
        die(f"LibreOffice could not convert {src} to {fmt}:\n{r.stderr}")
    return out


# ---------------------------------------------------------------- open / save
class Opened:
    def __init__(self, path):
        self.path = os.path.abspath(os.path.expanduser(path))
        if not os.path.exists(self.path):
            die(f"no such file: {self.path}")
        self.ext = os.path.splitext(self.path)[1].lower()
        self.work = tempfile.mkdtemp(prefix="docedit-")
        if self.ext == ".docx":
            self.docx_path = self.path
        elif self.ext in (".odt", ".doc", ".rtf", ".fodt", ".dotx", ".dot", ".ott", ".dotm"):
            self.docx_path = soffice(self.path, "docx:MS Word 2007 XML", self.work)
        else:
            die(f"can't edit {self.ext} files (use .docx, .odt or .doc)")
        self.doc = docx.Document(self.docx_path)

    def save(self, out=None):
        target = os.path.abspath(os.path.expanduser(out)) if out else self.path
        if os.path.exists(target):
            bdir = os.path.expanduser("~/.cache/docedit/backups")
            os.makedirs(bdir, exist_ok=True)
            stem, ext = os.path.splitext(os.path.basename(target))
            backup = os.path.join(bdir, f"{stem}-{time.strftime('%Y%m%d-%H%M%S')}{ext}")
            k = 2
            while os.path.exists(backup):
                backup = os.path.join(bdir, f"{stem}-{time.strftime('%Y%m%d-%H%M%S')}-{k}{ext}")
                k += 1
            shutil.copy2(target, backup)
            print(f"backup: {backup}")
        text = os.path.splitext(target)[1].lower()
        tmp = os.path.join(self.work, "edited.docx")
        self.doc.save(tmp)
        if text == ".docx":
            shutil.copy(tmp, target)
        elif text in (".odt", ".doc", ".pdf"):
            fmt = {".odt": "odt", ".doc": "doc:MS Word 97", ".pdf": "pdf:writer_pdf_Export"}[text]
            shutil.copy(soffice(tmp, fmt, self.work), target)
        else:
            die(f"can't save as {text}")
        print(f"saved: {target}")


# ---------------------------------------------------------------- helpers
def body_items(doc):
    """Top-level paragraphs and tables in document order: [('P', i, Paragraph) | ('T', j, Table)]."""
    items, pi, ti = [], 0, 0
    for el in doc.element.body.iterchildren():
        if el.tag == qn("w:p"):
            items.append(("P", pi, Paragraph(el, doc._body)))
            pi += 1
        elif el.tag == qn("w:tbl"):
            items.append(("T", ti, Table(el, doc._body)))
            ti += 1
    return items


def paragraphs(doc):
    return [x[2] for x in body_items(doc) if x[0] == "P"]


def tables(doc):
    return [x[2] for x in body_items(doc) if x[0] == "T"]


def para_range(spec, n):
    m = re.fullmatch(r"(\d+)(?:-(\d+))?", str(spec).strip())
    if not m:
        die(f"--para must be a number like 12 or a range like 12-15, not '{spec}'")
    a = int(m.group(1))
    b = int(m.group(2) or a)
    if a > b or b >= n:
        die(f"paragraph {spec} does not exist: the document has paragraphs 0-{n - 1}. Run inspect.")
    return range(a, b + 1)


def short(s, n=90):
    s = re.sub(r"\s+", " ", s).strip()
    return s if len(s) <= n else s[:n - 1] + "…"


def all_p_elements(doc):
    """Every w:p everywhere: body, tables, text boxes, content controls, headers, footers."""
    parts = [doc.element.body]
    for sec in doc.sections:
        for hf in (sec.header, sec.footer, sec.first_page_header, sec.first_page_footer, sec.even_page_header, sec.even_page_footer):
            try:
                if not hf.is_linked_to_previous or hf is sec.header or hf is sec.footer:
                    parts.append(hf._element)
            except Exception:
                pass
    seen = set()
    for part in parts:
        for p in part.iter(qn("w:p")):
            if id(p) not in seen:
                seen.add(id(p))
                yield p


def replace_in_p(p, old, new, limit=None):
    """Replace text across runs inside one w:p, keeping the formatting of the run where each match starts."""
    ts = [t for t in p.iter(qn("w:t"))]
    if not ts:
        return 0
    full = "".join(t.text or "" for t in ts)
    if old not in full:
        return 0
    starts, pos = [], 0
    for t in ts:
        starts.append(pos)
        pos += len(t.text or "")
    count = 0
    idx = full.find(old)
    matches = []
    while idx != -1 and (limit is None or len(matches) < limit):
        matches.append(idx)
        idx = full.find(old, idx + len(old))
    for m in reversed(matches):
        end = m + len(old)
        first = True
        for k, t in enumerate(ts):
            s, e = starts[k], starts[k] + len(t.text or "")
            if e <= m or s >= end:
                continue
            txt = t.text or ""
            a, b = max(m, s) - s, min(end, e) - s
            t.text = txt[:a] + (new if first else "") + txt[b:]
            t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
            first = False
        # recompute offsets for the next (earlier) match
        starts, pos = [], 0
        for t in ts:
            starts.append(pos)
            pos += len(t.text or "")
        count += 1
    return count


def fmt_runs(runs, a):
    for r in runs:
        if a.bold:
            r.bold = True
        if a.italic:
            r.italic = True
        if a.underline:
            r.underline = True
        if a.no_bold:
            r.bold = False
        if a.color:
            r.font.color.rgb = rgb(a.color)
        if a.highlight:
            if a.highlight.lower() not in HIGHLIGHTS:
                die(f"--highlight must be one of {', '.join(HIGHLIGHTS)}")
            r.font.highlight_color = HIGHLIGHTS[a.highlight.lower()]
        if a.size:
            r.font.size = Pt(a.size)
        if a.font:
            set_font(r, a.font)


def set_font(run_or_style, name):
    run_or_style.font.name = name
    el = run_or_style.element if hasattr(run_or_style, "element") else run_or_style._element
    rpr = el.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = rpr.makeelement(qn("w:rFonts"), {})
        rpr.append(rfonts)
    for k in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rfonts.set(qn(k), name)
    for k in ("w:asciiTheme", "w:hAnsiTheme", "w:cstheme", "w:eastAsiaTheme"):
        if rfonts.get(qn(k)) is not None:
            del rfonts.attrib[qn(k)]


def split_run_at(p, text):
    """Isolate `text` inside paragraph p into its own run(s); return those runs."""
    full = p.text
    i = full.find(text)
    if i < 0:
        return []
    out, pos = [], 0
    for r in list(p.runs):
        rt = r.text
        s, e = pos, pos + len(rt)
        pos = e
        a, b = max(i, s), min(i + len(text), e)
        if a >= b:
            continue
        before, mid, after = rt[:a - s], rt[a - s:b - s], rt[b - s:]
        r.text = mid
        if before:
            nb = copy.deepcopy(r._r)
            r._r.addprevious(nb)
            from docx.text.run import Run
            Run(nb, p).text = before
        if after:
            na = copy.deepcopy(r._r)
            r._r.addnext(na)
            from docx.text.run import Run
            Run(na, p).text = after
        out.append(r)
    return out


# ---------------------------------------------------------------- commands
def cmd_inspect(a):
    o = Opened(a.file)
    d = o.doc
    sec = d.sections[0]
    orient = "landscape" if sec.page_width > sec.page_height else "portrait"
    print(f"FILE {o.path}")
    print(f"PAGE {sec.page_width.inches:.2f}x{sec.page_height.inches:.2f}in {orient}, margins L{sec.left_margin.inches:.2f} R{sec.right_margin.inches:.2f} "
          f"T{sec.top_margin.inches:.2f} B{sec.bottom_margin.inches:.2f}in, {len(d.sections)} section(s)")
    full_text = []
    for name, hf in (("HEADER", sec.header), ("FOOTER", sec.footer)):
        txt = " | ".join(p.text for p in hf.paragraphs if p.text.strip())
        full_text = [txt] if name == "HEADER" else full_text + [txt]
        if txt:
            print(f"{name}: {short(txt, 120)}")
    styles_used = {}
    print("BODY (P = paragraph number for --para/--after, T = table number for --table)")
    for kind, i, obj in body_items(d):
        if kind == "P":
            t = obj.text
            full_text.append(t)
            st = obj.style.name if obj.style is not None else "?"
            styles_used[st] = styles_used.get(st, 0) + 1
            if not t.strip() and not a.full:
                if obj._p.xpath(".//w:drawing|.//w:pict"):
                    print(f"  P{i} [{st}] <image>")
                continue
            runs = [r for r in obj.runs if r.text.strip()]
            marks = []
            if runs and all(r.bold for r in runs):
                marks.append("bold")
            if obj.alignment is not None and obj.alignment != WD_ALIGN_PARAGRAPH.LEFT:
                marks.append(str(obj.alignment).split(".")[-1].split(" ")[0].lower())
            mk = f" ({', '.join(marks)})" if marks else ""
            print(f"  P{i} [{st}]{mk} {t if a.full else short(t)}")
        else:
            rows = obj.rows
            ncols = max((len(r.cells) for r in rows), default=0)
            print(f"  T{i} table {len(rows)} rows x {ncols} cols")
            limit = len(rows) if a.full else min(len(rows), 6)
            for r in range(limit):
                cells = []
                seen = set()
                for c in rows[r].cells:
                    if id(c._tc) in seen:
                        cells.append("<merged>")
                        continue
                    seen.add(id(c._tc))
                    cells.append(short(c.text, 28 if not a.full else 400))
                    full_text.append(c.text)
                print(f"     r{r}: " + " | ".join(cells))
            if limit < len(rows):
                print(f"     … {len(rows) - limit} more rows (use --full)")
    txt = "\n".join(full_text)
    ph = sorted(set(re.findall(r"\{\{[^}]+\}\}|\[[A-Z][A-Za-z /]{1,30}\]|«[^»]+»|<<[^>]+>>|_{5,}", txt)))
    if ph:
        print("PLACEHOLDERS: " + ", ".join(ph[:40]))
    print("STYLES USED: " + ", ".join(f"{k} ({v})" for k, v in sorted(styles_used.items(), key=lambda x: -x[1])))


def cmd_replace(a):
    o = Opened(a.file)
    pairs = []
    if a.json:
        with open(os.path.expanduser(a.json), encoding="utf-8") as f:
            pairs = list(json.load(f).items())
    elif a.find is not None and a.with_ is not None:
        pairs = [(a.find, a.with_)]
    else:
        die("give --find OLD --with NEW, or --json file.json")
    total, missing = 0, []
    for old, new in pairs:
        n = 0
        for p in all_p_elements(o.doc):
            left = None if (a.all or a.json) else 1 - n
            if left == 0:
                break
            n += replace_in_p(p, old, str(new), left)
        total += n
        print(f"replaced {n}x: {short(old, 40)!r} -> {short(str(new), 40)!r}")
        if n == 0:
            missing.append(old)
    if missing:
        print("not found (check exact spelling/case with inspect --full): " + ", ".join(repr(m) for m in missing))
    if total:
        o.save(a.out)
    else:
        die("nothing replaced, file not changed")


def get_table(o, i):
    ts = tables(o.doc)
    if not 0 <= i < len(ts):
        die(f"table {i} does not exist: the document has {len(ts)} table(s) (T0-T{len(ts) - 1}). Run inspect.")
    return ts[i]


def set_cell_text(cell, text):
    """Replace a cell's text, keeping the first run's formatting."""
    ps = cell.paragraphs
    first = ps[0]
    runs = first.runs
    if runs:
        runs[0].text = text
        for r in runs[1:]:
            r._r.getparent().remove(r._r)
    else:
        first.add_run(text)
    for extra in ps[1:]:
        extra._p.getparent().remove(extra._p)


def cmd_set_cell(a):
    o = Opened(a.file)
    t = get_table(o, a.table)
    if not (0 <= a.row < len(t.rows)) or not (0 <= a.col < len(t.rows[a.row].cells)):
        die(f"cell r{a.row} c{a.col} is outside table {a.table} ({len(t.rows)} rows x {len(t.columns)} cols)")
    set_cell_text(t.cell(a.row, a.col), a.text)
    print(f"set T{a.table} r{a.row} c{a.col}")
    o.save(a.out)


def cmd_fill_table(a):
    o = Opened(a.file)
    t = get_table(o, a.table)
    with open(os.path.expanduser(a.csv), newline="", encoding="utf-8") as f:
        data = [r for r in csv.reader(f) if any(c.strip() for c in r)]
    if a.start_row is not None:
        r0 = a.start_row
    else:  # first empty row after the header, else append
        r0 = len(t.rows)
        for ri in range(1, len(t.rows)):
            if not any(c.text.strip() for c in t.rows[ri].cells):
                r0 = ri
                break
    for k, vals in enumerate(data):
        ri = r0 + k
        if ri >= len(t.rows):  # add a row copied from the last one (keeps borders/shading)
            new_tr = copy.deepcopy(t.rows[-1]._tr)
            t._tbl.append(new_tr)
        row = t.rows[ri]
        for c, v in enumerate(vals[:len(row.cells)]):
            set_cell_text(row.cells[c], v)
    print(f"filled {len(data)} rows into T{a.table} starting at row {r0}")
    o.save(a.out)


def cmd_format(a):
    o = Opened(a.file)
    ps = paragraphs(o.doc)
    targets = []
    if a.para is not None:
        targets = [(ps[i], None) for i in para_range(a.para, len(ps))]
    elif a.match:
        for p in all_p_elements(o.doc):
            par = Paragraph(p, o.doc._body)
            if a.match in par.text:
                targets.append((par, a.match))
        if not targets:
            die(f"text {a.match!r} not found. Run inspect --full to see the exact wording.")
    else:
        die("give --para N (or N-M) or --match 'text'")
    for par, text in targets:
        runs = split_run_at(par, text) if (text and not a.whole) else par.runs
        fmt_runs(runs, a)
        if a.align:
            if a.align not in ALIGN:
                die(f"--align must be one of {', '.join(ALIGN)}")
            par.alignment = ALIGN[a.align]
        if a.style:
            try:
                par.style = o.doc.styles[a.style]
            except KeyError:
                die(f"no style named {a.style!r}. Styles: " + ", ".join(s.name for s in o.doc.styles if s.type == 1))
    print(f"formatted {len(targets)} paragraph(s)")
    o.save(a.out)


def cmd_style(a):
    o = Opened(a.file)
    try:
        st = o.doc.styles[a.name]
    except KeyError:
        names = [s.name for s in o.doc.styles if s.type == 1]
        die(f"no style named {a.name!r}. Paragraph styles: {', '.join(names)}")
    if a.font:
        set_font(st, a.font)
    if a.size:
        st.font.size = Pt(a.size)
    if a.color:
        st.font.color.rgb = rgb(a.color)
        rpr = st._element.get_or_add_rPr()
        c = rpr.find(qn("w:color"))
        if c is not None:
            for k in ("w:themeColor", "w:themeShade", "w:themeTint"):
                if c.get(qn(k)) is not None:
                    del c.attrib[qn(k)]
    if a.bold:
        st.font.bold = a.bold == "yes"
    if a.italic:
        st.font.italic = a.italic == "yes"
    n = 0
    if a.apply_runs:  # direct run formatting overrides styles: push the change into every run that uses this style
        for p in all_p_elements(o.doc):
            par = Paragraph(p, o.doc._body)
            if par.style is not None and par.style.name == a.name:
                for r in par.runs:
                    if a.font:
                        set_font(r, a.font)
                    if a.size:
                        r.font.size = Pt(a.size)
                    if a.color:
                        r.font.color.rgb = rgb(a.color)
                    if a.bold:
                        r.bold = a.bold == "yes"
                n += 1
    print(f"changed style {a.name!r}" + (f" and {n} paragraph(s) using it" if a.apply_runs else ""))
    o.save(a.out)


def cmd_insert(a):
    o = Opened(a.file)
    ps = paragraphs(o.doc)
    if a.after is not None:
        if not 0 <= a.after < len(ps):
            die(f"paragraph {a.after} does not exist (0-{len(ps) - 1})")
        anchor, where = ps[a.after], "after"
    elif a.before is not None:
        if not 0 <= a.before < len(ps):
            die(f"paragraph {a.before} does not exist (0-{len(ps) - 1})")
        anchor, where = ps[a.before], "before"
    else:
        die("give --after N or --before N")
    lines = a.text.split("\\n") if "\\n" in a.text else [a.text]
    for line in (lines if where == "before" else reversed(lines)):
        new_p = copy.deepcopy(anchor._p)
        for child in list(new_p):
            if child.tag != qn("w:pPr"):
                new_p.remove(child)
        (anchor._p.addnext if where == "after" else anchor._p.addprevious)(new_p)
        par = Paragraph(new_p, anchor._parent)
        run = par.add_run(line)
        src = [r for r in anchor.runs if r.text.strip()]
        if src and src[0]._r.rPr is not None:
            run._r.insert(0, copy.deepcopy(src[0]._r.rPr))
        if a.style:
            try:
                par.style = o.doc.styles[a.style]
            except KeyError:
                die(f"no style named {a.style!r}. Styles: " + ", ".join(s.name for s in o.doc.styles if s.type == 1))
    print(f"inserted {len(lines)} paragraph(s) {where} P{a.after if a.after is not None else a.before}")
    o.save(a.out)


def cmd_delete(a):
    o = Opened(a.file)
    ps = paragraphs(o.doc)
    rng = para_range(a.para, len(ps))
    for i in reversed(list(rng)):
        print(f"deleted P{i}: {short(ps[i].text, 60)}")
        ps[i]._p.getparent().remove(ps[i]._p)
    o.save(a.out)


def cmd_page(a):
    o = Opened(a.file)
    for s in o.doc.sections:
        if a.paper:
            w, h = {"letter": (8.5, 11), "a4": (8.27, 11.69)}[a.paper]
            if s.page_width > s.page_height:
                w, h = h, w
            s.page_width, s.page_height = Inches(w), Inches(h)
        if a.orientation:
            land = a.orientation == "landscape"
            if land != (s.page_width > s.page_height):
                s.page_width, s.page_height = s.page_height, s.page_width
            s.orientation = WD_ORIENT.LANDSCAPE if land else WD_ORIENT.PORTRAIT
        if a.margins is not None:
            m = Inches(a.margins)
            s.left_margin = s.right_margin = s.top_margin = s.bottom_margin = m
    print("page settings changed")
    o.save(a.out)


def cmd_build(a):
    tpl = os.path.abspath(os.path.expanduser(a.template))
    out = os.path.abspath(os.path.expanduser(a.out))
    if out == tpl:
        die("--out must be a new file: never overwrite the template")
    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
    import mdbuild
    with open(os.path.expanduser(a.md), encoding="utf-8") as f:
        md = f.read()
    o = Opened(tpl)
    accent = None
    if a.accent:
        accent = "#" + str(rgb(a.accent))
    fm, where, b = mdbuild.build_into(o.doc, md, accent)
    print(f"template: {tpl} (body text {b.base_font} {b.base_size:g}pt, accent {b.accent}); content {where}")
    o.path = out  # save as the new file
    o.save(out)
    for w in mdbuild.WARN:
        print(f"warning: {w}")
    if a.preview:
        a.file = out
        cmd_preview(a)


def cmd_preview(a):
    path = os.path.abspath(os.path.expanduser(a.file))
    work = tempfile.mkdtemp(prefix="docedit-preview-")
    pdf = path if path.lower().endswith(".pdf") else soffice(path, "pdf:writer_pdf_Export", work)
    subprocess.run(["pdftoppm", "-png", "-r", "70", pdf, os.path.join(work, "page")], check=True)
    pages = sorted(p for p in os.listdir(work) if p.endswith(".png"))
    print(f"pages: {len(pages)}")
    for p in pages:
        print(f"preview: {os.path.join(work, p)}")


def main():
    ap = argparse.ArgumentParser(description="Inspect and edit existing .docx/.odt documents")
    sub = ap.add_subparsers(dest="cmd", required=True)

    def add(name, fn, **kw):
        p = sub.add_parser(name, **kw)
        p.add_argument("file")
        p.set_defaults(fn=fn)
        if name not in ("inspect", "preview"):
            p.add_argument("--out", help="save to this file instead of over FILE")
        return p

    p = add("inspect", cmd_inspect)
    p.add_argument("--full", action="store_true", help="show full text, empty paragraphs and every table row")
    p = add("replace", cmd_replace)
    p.add_argument("--find")
    p.add_argument("--with", dest="with_")
    p.add_argument("--all", action="store_true", help="replace every occurrence (default: first only)")
    p.add_argument("--json", help='JSON object {"old": "new", ...}; replaces every occurrence of each')
    p = add("set-cell", cmd_set_cell)
    p.add_argument("--table", type=int, required=True)
    p.add_argument("--row", type=int, required=True)
    p.add_argument("--col", type=int, required=True)
    p.add_argument("--text", required=True)
    p = add("fill-table", cmd_fill_table)
    p.add_argument("--table", type=int, required=True)
    p.add_argument("--csv", required=True)
    p.add_argument("--start-row", type=int, help="first row to write (0 = header row). Default: first empty row, else add rows at the end")
    p = add("format", cmd_format)
    p.add_argument("--para")
    p.add_argument("--match")
    p.add_argument("--whole", action="store_true", help="with --match: format the whole paragraph, not just the matched words")
    for flag in ("--bold", "--italic", "--underline", "--no-bold"):
        p.add_argument(flag, action="store_true")
    p.add_argument("--color")
    p.add_argument("--highlight")
    p.add_argument("--size", type=float)
    p.add_argument("--font")
    p.add_argument("--align")
    p.add_argument("--style", help="apply a named paragraph style")
    p = add("style", cmd_style)
    p.add_argument("--name", required=True)
    p.add_argument("--font")
    p.add_argument("--size", type=float)
    p.add_argument("--color")
    p.add_argument("--bold", choices=["yes", "no"])
    p.add_argument("--italic", choices=["yes", "no"])
    p.add_argument("--apply-runs", action="store_true", help="also force it onto text that has its own direct formatting")
    p = add("insert", cmd_insert)
    p.add_argument("--after", type=int)
    p.add_argument("--before", type=int)
    p.add_argument("--text", required=True)
    p.add_argument("--style")
    p = add("delete", cmd_delete)
    p.add_argument("--para", required=True)
    p = add("page", cmd_page)
    p.add_argument("--margins", type=float)
    p.add_argument("--orientation", choices=["portrait", "landscape"])
    p.add_argument("--paper", choices=["letter", "a4"])
    add("preview", cmd_preview)
    p = sub.add_parser("build", help="write a Markdown file into a template (letterhead etc.) as a new document")
    p.add_argument("--template", required=True)
    p.add_argument("--md", required=True)
    p.add_argument("--out", required=True)
    p.add_argument("--accent", help="colour for headings/tables (default: the template's own brand colour)")
    p.add_argument("--preview", action="store_true")
    p.set_defaults(fn=cmd_build)
    a = ap.parse_args()
    a.fn(a)


if __name__ == "__main__":
    main()
