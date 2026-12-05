"""Tien ich thao tac file .docx (python-docx + XML)."""
import copy
import os
import re

from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH as AL, WD_LINE_SPACING, WD_COLOR_INDEX
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, Cm, Emu, RGBColor
from docx.table import Table
from docx.text.paragraph import Paragraph

CENTER, LEFT, RIGHT, JUSTIFY = AL.CENTER, AL.LEFT, AL.RIGHT, AL.JUSTIFY
DOTS = re.compile(r"\.{3,}|\u2026")


# ---------------- Phong chu ----------------
def set_rfonts(rpr, name):
    rf = rpr.find(qn("w:rFonts"))
    if rf is None:
        rf = OxmlElement("w:rFonts")
        rpr.insert(0, rf)
    for a in ("w:asciiTheme", "w:hAnsiTheme", "w:cstheme", "w:eastAsiaTheme"):
        if rf.get(qn(a)) is not None:
            del rf.attrib[qn(a)]
    for a in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rf.set(qn(a), name)


def font_run(run, name=None, size=None, bold=None, italic=None, underline=None):
    f = run.font
    if name:
        f.name = name
        set_rfonts(run._r.get_or_add_rPr(), name)
    if size is not None:
        f.size = Pt(size)
    if bold is not None:
        f.bold = bold
    if italic is not None:
        f.italic = italic
    if underline is not None:
        f.underline = underline


def style_font(style, name, size=None):
    style.font.name = name
    set_rfonts(style.element.get_or_add_rPr(), name)
    if size is not None:
        style.font.size = Pt(size)


# ---------------- Doan van ----------------
def set_line(pf, spec):
    s = (spec or "").strip().lower()
    if "pt" in s:
        v = float(re.sub(r"[^0-9.,]", "", s).replace(",", ".") or 18)
        pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        pf.line_spacing = Pt(v)
    else:
        try:
            v = float(s.replace(",", ".")) if s else 1.0
        except ValueError:
            v = 1.0
        if v <= 1.001:
            pf.line_spacing_rule = WD_LINE_SPACING.SINGLE
        else:
            pf.line_spacing = v


def fmt_par(p, align=None, before=0, after=0, line="1", first_cm=0.0, left_pt=0, right_pt=0):
    pf = p.paragraph_format
    if align is not None:
        p.alignment = align
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    pf.left_indent = Pt(left_pt)
    pf.right_indent = Pt(right_pt)
    pf.first_line_indent = Cm(first_cm) if first_cm else Pt(0)
    set_line(pf, line)


def split_marks(text):
    """'a **b** __c__' -> [(a, None), (b, 'B'), (c, 'I')]"""
    out, i, buf = [], 0, ""
    while i < len(text):
        tk = text[i:i + 2]
        if tk in ("**", "__"):
            j = text.find(tk, i + 2)
            if j > 0:
                if buf:
                    out.append((buf, None))
                    buf = ""
                out.append((text[i + 2:j], "B" if tk == "**" else "I"))
                i = j + 2
                continue
        buf += text[i]
        i += 1
    if buf:
        out.append((buf, None))
    return out


def write_runs(p, text, font, size, bold=False, italic=False, underline=False, dots=True):
    """Ghi chu vao doan; ho tro **dam**, __nghieng__; to vang dau ..."""
    for seg, mk in split_marks(text):
        b = True if mk == "B" else bold
        it = True if mk == "I" else italic
        pos = 0
        for m in (DOTS.finditer(seg) if dots else []):
            if m.start() > pos:
                font_run(p.add_run(seg[pos:m.start()]), font, size, b, it, underline)
            r = p.add_run(m.group(0))
            font_run(r, font, size, b, it, underline)
            r.font.highlight_color = WD_COLOR_INDEX.YELLOW
            pos = m.end()
        if pos < len(seg):
            font_run(p.add_run(seg[pos:]), font, size, b, it, underline)


def top_border(p, left_pt, right_pt):
    pf = p.paragraph_format
    pf.left_indent = Pt(max(0, left_pt))
    pf.right_indent = Pt(max(0, right_pt))
    ppr = p._p.get_or_add_pPr()
    bdr = ppr.find(qn("w:pBdr"))
    if bdr is None:
        bdr = OxmlElement("w:pBdr")
        insert_ordered(ppr, bdr, PPR_AFTER_BDR)
    top = OxmlElement("w:top")
    top.set(qn("w:val"), "single")
    top.set(qn("w:sz"), "6")
    top.set(qn("w:space"), "1")
    top.set(qn("w:color"), "auto")
    bdr.append(top)


W_NS = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
PPR_AFTER_BDR = {"shd", "tabs", "suppressAutoHyphens", "kinsoku", "wordWrap", "overflowPunct", "topLinePunct",
                 "autoSpaceDE", "autoSpaceDN", "bidi", "adjustRightInd", "snapToGrid", "spacing", "ind",
                 "contextualSpacing", "mirrorIndents", "suppressOverlap", "jc", "textDirection", "textAlignment",
                 "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr", "sectPr", "pPrChange"}


def insert_ordered(parent, el, after_names):
    """Chen el truoc phan tu con dau tien co ten thuoc after_names (giu dung thu tu schema)."""
    for ch in parent:
        if ch.tag.replace(W_NS, "") in after_names:
            ch.addprevious(el)
            return
    parent.append(el)


def ke_par(p, font):
    """Doan rong chi de ve duong ke (co 2, cao 3pt)."""
    r = p.add_run("")
    font_run(r, font, 2)
    fmt_par(p, None, 0, 0, "3pt")


# ---------------- Do rong chu ----------------
_FONT_CACHE = {}


def _font_file(name, bold, italic):
    base = {"times new roman": "times"}.get(name.lower())
    if not base:
        return None
    suffix = {(False, False): ".ttf", (True, False): "bd.ttf", (False, True): "i.ttf", (True, True): "bi.ttf"}[(bold, italic)]
    windir = os.environ.get("WINDIR", r"C:\Windows")
    for d in (os.path.join(windir, "Fonts"), "/usr/share/fonts/truetype/msttcorefonts"):
        f = os.path.join(d, base + suffix)
        if os.path.exists(f):
            return f
    return None


def text_width_pt(text, size, bold=False, italic=False, font="Times New Roman"):
    text = text or ""
    if not text:
        return 0.0
    try:
        from PIL import ImageFont
        f = _font_file(font, bold, italic)
        if f:
            key = (f, size)
            if key not in _FONT_CACHE:
                _FONT_CACHE[key] = ImageFont.truetype(f, int(size * 20))
            return _FONT_CACHE[key].getlength(text) / 20.0
    except Exception:
        pass
    # Uoc luong cho Times New Roman
    k = 0.56 if text.isupper() else 0.47
    if bold:
        k += 0.04
    return len(text) * size * k


# ---------------- Bang ----------------
def table_fixed(tbl, widths_pt):
    t = tbl._tbl
    tblPr = t.tblPr
    for tag in ("w:tblBorders", "w:tblLayout", "w:tblW", "w:tblStyle"):
        e = tblPr.find(qn(tag))
        if e is not None:
            tblPr.remove(e)
    w = OxmlElement("w:tblW")
    w.set(qn("w:w"), str(int(sum(widths_pt) * 20)))
    w.set(qn("w:type"), "dxa")
    tblPr.append(w)
    lay = OxmlElement("w:tblLayout")
    lay.set(qn("w:type"), "fixed")
    tblPr.append(lay)
    b = OxmlElement("w:tblBorders")
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        e = OxmlElement("w:" + side)
        e.set(qn("w:val"), "nil")
        b.append(e)
    tblPr.append(b)
    # sap xep lai theo thu tu schema: tblStyle?, ..., tblW, jc, ..., tblBorders, ..., tblLayout, tblCellMar, tblLook
    order = ["w:tblStyle", "w:tblpPr", "w:tblOverlap", "w:bidiVisual", "w:tblStyleRowBandSize", "w:tblStyleColBandSize",
             "w:tblW", "w:jc", "w:tblCellSpacing", "w:tblInd", "w:tblBorders", "w:shd", "w:tblLayout", "w:tblCellMar",
             "w:tblLook", "w:tblCaption", "w:tblDescription"]
    kids = list(tblPr)
    kids.sort(key=lambda e: order.index(e.tag.replace("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}", "w:"))
              if e.tag.replace("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}", "w:") in order else 99)
    for e in kids:
        tblPr.remove(e)
        tblPr.append(e)
    grid = t.tblGrid
    cols = grid.findall(qn("w:gridCol"))
    for gc, wv in zip(cols, widths_pt):
        gc.set(qn("w:w"), str(int(wv * 20)))
    for row in tbl.rows:
        for c, wv in zip(row.cells, widths_pt):
            c.width = Emu(int(wv * 12700))


def cell_margins_pt(tbl):
    """Le trai + phai mac dinh cua o (5,4pt moi ben)."""
    return 10.8


def cell_lines(cell, specs, font):
    """specs: list of dict(text,size,bold,italic,ul,align,kind,ratio,min_cm,ref)"""
    tc = cell._tc
    for p in list(tc.findall(qn("w:p"))):
        tc.remove(p)
    pars = []
    for sp in specs:
        p = cell.add_paragraph()
        fmt_par(p, sp.get("align", CENTER), sp.get("before", 0), 0, "1")
        if sp.get("kind") == "KE":
            ke_par(p, font)
        else:
            write_runs(p, sp["text"], font, sp["size"], sp.get("bold", False), sp.get("italic", False),
                       sp.get("ul", False))
        pars.append(p)
    return pars


def draw_ke(cell_width_pt, specs, pars, font):
    avail = cell_width_pt - cell_margins_pt(None)
    for i, sp in enumerate(specs):
        if sp.get("kind") != "KE":
            continue
        w = 0.0
        for k in sp.get("ref", []):
            if 0 <= k < len(specs):
                spk = specs[k]
                w = max(w, text_width_pt(spk["text"].replace("**", "").replace("__", ""), spk["size"],
                                         spk.get("bold", False), spk.get("italic", False), font))
        w *= sp.get("ratio", 1)
        w = max(w, sp.get("min_cm", 0) * 28.3465)
        w = min(w, avail)
        if sp.get("align") == RIGHT:
            top_border(pars[i], avail - w, 0)
        else:
            top_border(pars[i], (avail - w) / 2, (avail - w) / 2)


def new_table_at(doc, anchor_el, cols, before=True):
    """Tao bang moi (1 hang) dat truoc/sau phan tu anchor."""
    tbl = doc.add_table(rows=1, cols=cols)
    el = tbl._tbl
    el.getparent().remove(el)
    if before:
        anchor_el.addprevious(el)
    else:
        anchor_el.addnext(el)
    return tbl


def body_items(doc):
    """Cac phan tu cap than van ban theo thu tu: ('p', Paragraph) hoac ('t', Table)."""
    out = []
    for el in doc.element.body.iterchildren():
        if el.tag == qn("w:p"):
            out.append(("p", Paragraph(el, doc._body)))
        elif el.tag == qn("w:tbl"):
            out.append(("t", Table(el, doc._body)))
    return out


def clean(s):
    return (s or "").replace("\x07", "").replace("\r", "").strip()


def table_text(tbl):
    return "\n".join(p.text for p in iter_paragraphs_el(tbl._tbl, tbl._parent))


def iter_paragraphs_el(el, parent):
    for p in el.iter(qn("w:p")):
        yield Paragraph(p, parent)


# ---------------- So trang ----------------
def page_number_header(section, font, size):
    section.different_first_page_header_footer = True
    h = section.header
    h.is_linked_to_previous = False
    has = any("PAGE" in (f.get(qn("w:instr")) or "") for f in h._element.iter(qn("w:fldSimple"))) or \
        any("PAGE" in (it.text or "") for it in h._element.iter(qn("w:instrText")))
    if not has:
        for p in list(h._element.findall(qn("w:p"))):
            h._element.remove(p)
        p = h.add_paragraph()
        fld = OxmlElement("w:fldSimple")
        fld.set(qn("w:instr"), " PAGE ")
        r = OxmlElement("w:r")
        t = OxmlElement("w:t")
        t.text = "1"
        r.append(t)
        fld.append(r)
        p._p.append(fld)
    from docx.text.run import Run
    for p in h.paragraphs:
        p.alignment = CENTER
        for r in p._p.iter(qn("w:r")):
            font_run(Run(r, p), font, size)
    # trang 1 khong so
    fh = section.first_page_header
    fh.is_linked_to_previous = False
