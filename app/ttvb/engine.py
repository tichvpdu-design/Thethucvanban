"""Dung van ban moi va dinh dang van ban co san theo the thuc."""
import copy
import datetime
import re

from docx import Document
from docx.enum.section import WD_ORIENT
from docx.oxml.ns import qn
from docx.shared import Pt, Cm, Mm

from . import wx
from .config import lines as split_lines, join_lines, is_yes, num
from .wx import CENTER, LEFT, RIGHT, JUSTIFY

PT_PER_CM = 28.3465


# ================= So, ky hieu, ngay thang =================
def ky_hieu(ctx, so, la_cv):
    m = ctx.pv("MAU_KY_HIEU_CV" if la_cv else "MAU_KY_HIEU") or "{SO}-{LOAI}/{CQ}"
    so = (so or "").strip()
    if not so:
        so = "      "
    elif so.isdigit() and int(so) < 10:
        so = "%02d" % int(so)
    return m.replace("{SO}", so).replace("{LOAI}", ctx.loai.get("VIET_TAT", "")).replace("{CQ}", ctx.cq.get("KY_HIEU", ""))


def so_line(ctx, so):
    pre = ctx.pv("TIEN_TO_SO") or "Số"
    return pre + " " + ky_hieu(ctx, so, ctx.is_cv)


def date_line(ctx, d, m, y):
    d, m, y = (d or "").strip(), (m or "").strip(), (y or "").strip()
    if not d:
        d = "     "
    elif d.isdigit() and int(d) < 10:
        d = "%02d" % int(d)
    if not m:
        m = "     "
    elif m.isdigit() and int(m) < 3:
        m = "%02d" % int(m)
    if not y:
        y = str(datetime.date.today().year)
    return "%s, ngày %s tháng %s năm %s" % (ctx.cq.get("DIA_DANH", ""), d, m, y)


def tokens(ctx, s):
    return (s.replace("{TEN_DAY_DU}", ctx.cq.get("TEN_DAY_DU", ""))
            .replace("{DIA_DANH}", ctx.cq.get("DIA_DANH", ""))
            .replace("{NAM}", str(datetime.date.today().year)))


def page_text_width(doc):
    s = doc.sections[0]
    return (s.page_width - s.left_margin - s.right_margin) / 12700.0


# ================= Khoi tieu de =================
def _ls(text, size, bold=False, italic=False, ul=False, align=CENTER, **kw):
    d = dict(text=text, size=size, bold=bold, italic=italic, ul=ul, align=align)
    d.update(kw)
    return d


def header_specs(ctx, so, d, m, y, ty_cv):
    cq = ctx.cq
    two_rows = ctx.py("NGAY_CUNG_HANG_SO")
    szL = ctx.pn("CO_GOC_TRAI", 13)
    gach = "GACH" in ctx.pv("KIEU_GACH_TIEU_DE").upper()
    L1, R1, L2, R2 = [], [], [], []
    for x in split_lines(cq.get("DONG_TREN")):
        if x.strip():
            L1.append(_ls(x.strip(), szL))
    n_top = len(L1)
    for x in split_lines(cq.get("TEN")):
        if x.strip():
            L1.append(_ls(x.strip(), szL, bold=True))
    n_ten = len(L1)
    if ctx.pv("DAU_SAO"):
        L1.append(_ls(ctx.pv("DAU_SAO"), szL))
    ratio = ctx.pn("KE_DUOI_CO_QUAN", 0)
    if ratio > 0 and n_ten > n_top:
        L1.append(_ls("", 2, kind="KE", ratio=ratio, min_cm=1.2, ref=list(range(n_top, n_ten))))
    so_specs = [_ls(so_line(ctx, so), szL)]
    if ty_cv:
        pre = ctx.pv("TIEN_TO_TRICH_YEU_CV")
        sz = ctx.pn("CO_TRICH_YEU_CV", 12)
        it = ctx.py("TRICH_YEU_CV_NGHIENG")
        for i, t in enumerate(ty_cv):
            if i == 0 and pre:
                t = pre + " " + t
            so_specs.append(_ls(t, sz, italic=it))
    (L2 if two_rows else L1).extend(so_specs)

    al = RIGHT if ctx.pv("CAN_TIEU_DE").upper().startswith("PH") else CENTER
    R1.append(_ls(ctx.pv("TIEU_DE_1"), ctx.pn("CO_TIEU_DE_1", 13), bold=True, ul=gach, align=al))
    if ctx.pv("TIEU_DE_2"):
        R1.append(_ls(ctx.pv("TIEU_DE_2"), ctx.pn("CO_TIEU_DE_2", 14), bold=True, ul=gach, align=al))
    if not gach:
        i = len(R1) - 1
        R1.append(_ls("", 2, align=al, kind="KE", ratio=1, min_cm=0, ref=[i]))
    date = _ls(date_line(ctx, d, m, y), ctx.pn("CO_NGAY", 14), italic=True, align=al)
    if two_rows:
        R2.append(date)
    else:
        R1.append(_ls("", szL, align=al))
        R1.append(date)
    return two_rows, L1, R1, L2, R2


def build_header(doc, ctx, anchor_el, before, so, d, m, y, ty_cv):
    two_rows, L1, R1, L2, R2 = header_specs(ctx, so, d, m, y, ty_cv)
    tbl = wx.new_table_at(doc, anchor_el, 2, before)
    if two_rows:
        tbl.add_row()
    avail = page_text_width(doc)
    wL = ctx.pn("RONG_COT_TRAI", 7) * PT_PER_CM
    font = ctx.font
    # Cot phai du rong de tieu de khong xuong dong
    need = max([wx.text_width_pt(x["text"], x["size"], x["bold"], x["italic"], font) for x in R1 + R2
                if x.get("kind") != "KE"] or [0]) + wx.cell_margins_pt(None) + 4
    if avail - wL < need:
        wL = max(avail - need, 5 * PT_PER_CM)
    wx.table_fixed(tbl, [wL, avail - wL])
    c11, c12 = tbl.cell(0, 0), tbl.cell(0, 1)
    p1 = wx.cell_lines(c11, L1, font)
    p2 = wx.cell_lines(c12, R1, font)
    if two_rows:
        if L2:
            L2[0]["before"] = 6
        if R2:
            R2[0]["before"] = 6
        wx.cell_lines(tbl.cell(1, 0), L2, font)
        wx.cell_lines(tbl.cell(1, 1), R2, font)
    wx.draw_ke(wL, L1, p1, font)
    wx.draw_ke(avail - wL, R1, p2, font)
    return tbl


# ================= Doan van than van ban =================
class Writer:
    """Them doan vao cuoi than van ban (truoc sectPr)."""

    def __init__(self, doc, ctx):
        self.doc, self.ctx = doc, ctx

    def add(self, text, align=JUSTIFY, size=None, bold=False, italic=False, before=0, after=0, line="1", ind=0.0):
        p = self.doc.add_paragraph()
        wx.fmt_par(p, align, before, after, line, ind)
        size = size or self.ctx.pn("CO_CHU", 14)
        if text:
            wx.write_runs(p, text, self.ctx.font, size, bold, italic)
        else:
            wx.font_run(p.add_run(""), self.ctx.font, size)
        return p

    def ke(self, width_pt):
        p = self.doc.add_paragraph()
        wx.ke_par(p, self.ctx.font)
        wx.fmt_par(p, CENTER, 3, 6, "3pt")
        avail = page_text_width(self.doc)
        w = min(max(width_pt, 3 * PT_PER_CM), avail)
        wx.top_border(p, (avail - w) / 2, (avail - w) / 2)
        return p


def add_title(w, ctx, ty_lines):
    sz = ctx.pn("CO_TRICH_YEU", 14)
    gd = ctx.pv("GIAN_DONG_TIEU_DE")
    w.add(ctx.loai.get("TEN", "").upper(), CENTER, ctx.pn("CO_TEN_LOAI", 14), True, False,
          ctx.pn("TRUOC_TEN_LOAI", 12), 0, gd)
    for t in ty_lines:
        w.add(t, CENTER, sz, True, False, 0, 0, gd)
    ke = ctx.pv("KIEU_KE_TRICH_YEU")
    if "KENGANG" in ke.upper():
        wmax = max([wx.text_width_pt(t, sz, True, False, ctx.font) for t in ty_lines] or [0])
        w.ke(wmax * ctx.pn("KE_TRICH_YEU_TY_LE", 0.4))
    elif ke:
        w.add(ke, CENTER, sz, False, False, 0, 6, gd)


def kg_style(ctx):
    """(dam, nghieng) cua chu Kinh gui va cua ten noi gui."""
    return (ctx.py("KINH_GUI_DAM"), ctx.py("KINH_GUI_NGHIENG"),
            ctx.py("NOI_GUI_DAM"), ctx.py("NOI_GUI_NGHIENG"))


def write_kg(p, ctx, sz, label, rest):
    """Ghi 'Kinh gui:' va ten noi gui voi kieu chu rieng."""
    lb, li, rb, ri = kg_style(ctx)
    if label:
        wx.font_run(p.add_run(label), ctx.font, sz, lb, li, False)
    if rest:
        wx.write_runs(p, rest, ctx.font, sz, rb, ri)


def add_kinh_gui(w, ctx, label, recipients):
    sz = ctx.pn("CO_KINH_GUI", 14)
    lbl = label + ":"
    rec = [r.strip().lstrip("-").strip().rstrip(";.,") for r in recipients if r.strip()] or ["..."]
    if len(rec) == 1:
        p = w.add("", CENTER, sz, False, False, 12, 6, "1")
        for r in list(p.runs):
            r._r.getparent().remove(r._r)
        write_kg(p, ctx, sz, lbl, " " + rec[0] + ".")
    else:
        p = w.add("", CENTER, sz, False, False, 12, 0, "1")
        for r in list(p.runs):
            r._r.getparent().remove(r._r)
        write_kg(p, ctx, sz, lbl, "")
        for i, r in enumerate(rec):
            tail = ";" if i < len(rec) - 1 else "."
            p = w.add("", LEFT, sz, False, False, 0, 0, "1")
            for x in list(p.runs):
                x._r.getparent().remove(x._r)
            write_kg(p, ctx, sz, "", "- " + r + tail)
            p.paragraph_format.left_indent = Cm(4)
        w.doc.paragraphs[-1].paragraph_format.space_after = Pt(6)


def restyle_kg(p, ctx, is_label_line):
    """Dinh dang lai doan Kinh gui trong van ban co san."""
    sz = ctx.pn("CO_KINH_GUI", 14)
    simple = all(ch.tag in (qn("w:pPr"), qn("w:r"), qn("w:proofErr"), qn("w:bookmarkStart"), qn("w:bookmarkEnd"))
                 for ch in p._p)
    simple = simple and not any(r._r.find(qn("w:footnoteReference")) is not None or r._r.find(qn("w:fldChar")) is not None
                                for r in p.runs)
    lb, li, rb, ri = kg_style(ctx)
    if not simple:
        for r in p.runs:
            wx.font_run(r, ctx.font, sz, rb, ri)
        return
    t = p.text
    for r in list(p._p.findall(qn("w:r"))):
        p._p.remove(r)
    if is_label_line and ":" in t:
        k = t.index(":") + 1
        write_kg(p, ctx, sz, t[:k], t[k:])
    else:
        write_kg(p, ctx, sz, "", t)


def body_line_spec(ctx, s):
    al, b, it, ind = JUSTIFY, False, False, ctx.pn("LUI_DAU_DONG", 1)
    for tag, fn in (("[DN]", lambda: (JUSTIFY, True, True, ind)), ("[G]", lambda: (CENTER, True, False, 0)),
                    ("[C]", lambda: (CENTER, False, False, 0)), ("[D]", lambda: (JUSTIFY, True, False, ind)),
                    ("[N]", lambda: (JUSTIFY, False, True, ind)), ("[S]", lambda: (LEFT, False, False, 0))):
        if s.startswith(tag):
            al, b, it, ind = fn()
            s = s[len(tag):]
            break
    return s, al, b, it, ind


def add_body(w, ctx, text):
    sz = ctx.pn("CO_CHU", 14)
    bf, af, gd = ctx.pn("CACH_TRUOC", 6), ctx.pn("CACH_SAU", 0), ctx.pv("GIAN_DONG")
    for raw in split_lines(text or "..."):
        s, al, b, it, ind = body_line_spec(ctx, tokens(ctx, raw.rstrip()))
        w.add(s, al, sz, b, it, bf, af, gd, ind)


# ================= Chu ky, noi nhan =================
def sig_lines(ctx):
    nk, cq = ctx.nk, ctx.cq
    cv = [x.strip() for x in split_lines(nk.get("CHUC_VU")) if x.strip()]
    cv_txt = join_lines(nk.get("CHUC_VU"))
    tapthe = join_lines(cq.get("TAP_THE"))
    dau = join_lines(cq.get("CHUC_VU_DAU"))
    is_head = cv_txt.upper() == dau.upper()
    qTM, qKT, qTL = ctx.pv("QH_THAY_MAT"), ctx.pv("QH_KY_THAY"), ctx.pv("QH_THUA_LENH")
    qTUQ, qQ = ctx.pv("QH_THUA_UY_QUYEN"), ctx.pv("QH_QUYEN")
    cv_dam = ctx.py("CHUC_VU_DAM")
    mode = ctx.ht
    if mode == 0:
        hm = re.sub(r"[/. +]", "", (nk.get("HT_MAC_DINH") or "").upper())
        mode = {"TT": 1, "TM": 2, "KT": 3, "TMKT": 4, "TL": 5, "TUQ": 6, "Q": 7}.get(hm, 0)
    if mode == 0:
        if tapthe:
            mode = 2 if (is_head or not ctx.py("KY_THAY_TRONG_TAP_THE")) else 4
        else:
            mode = 1 if is_head else 3
    if mode in (2, 4) and (not tapthe or not qTM):
        ctx.warnings.append("Cơ quan chưa khai báo “Tập thể lãnh đạo” nên không ký thay mặt được; đã chuyển sang ký trực tiếp.")
        mode = 1
    if mode == 6 and not qTUQ:
        ctx.warnings.append("Khối %s chưa khai báo ký hiệu thừa ủy quyền; đã chuyển sang ký trực tiếp." % ctx.khoi)
        mode = 1
    tl_to = tapthe if ("TAP" in ctx.pv("THUA_LENH_THEO").upper() and tapthe) else dau

    def cvs(dam):
        return [(s, False if s == "kiêm" else dam) for s in cv]

    out = []
    if mode == 1:
        out = cvs(True)
    elif mode == 2:
        out = [(qTM + " " + tapthe, True)] + cvs(cv_dam)
    elif mode == 3:
        out = [(qKT + " " + dau, True)] + cvs(cv_dam)
    elif mode == 4:
        out = [(qTM + " " + tapthe, True), (qKT + " " + dau, True)] + cvs(cv_dam)
    elif mode == 5:
        out = [(qTL + " " + tl_to, True)] + cvs(cv_dam)
    elif mode == 6:
        out = [(qTUQ + " " + dau, True)] + cvs(cv_dam)
    elif mode == 7:
        out = [(qQ + " " + dau, True)]
    return out


def norm_noi_nhan(src):
    out = []
    for s in src:
        s = wx.clean(s)
        s = s.lstrip("-+ –\t")
        while s and not s.endswith("...") and s[-1] in ";,. ":
            s = s[:-1]
        if s:
            out.append(s)
    return out


def default_noi_nhan(ctx):
    nn = []
    if ctx.loai.get("NOI_NHAN_DAU"):
        nn.append(ctx.loai["NOI_NHAN_DAU"])
    nn.append("...")
    nn.append(ctx.cq.get("LUU") or "Lưu ...")
    return nn


def build_sig(doc, ctx, anchor_el, before, noi_nhan):
    kieu = ctx.pv("NOI_NHAN_KIEU").upper()
    sz, szD, szK = ctx.pn("NOI_NHAN_CO", 12), ctx.pn("NOI_NHAN_DONG_CO", 11), ctx.pn("CO_CHU_KY", 14)
    Lc = [_ls(ctx.pv("NOI_NHAN_CHU") or "Nơi nhận:", sz, "DAM" in kieu, "NGHIENG" in kieu, "GACH" in kieu, LEFT)]
    nn = norm_noi_nhan(noi_nhan)
    for i, s in enumerate(nn):
        Lc.append(_ls("- " + s + (";" if i < len(nn) - 1 else "."), szD, align=LEFT))
    Rc = [_ls(t, szK, b) for t, b in sig_lines(ctx)]
    Rc += [_ls("", szK) for _ in range(int(ctx.pn("DONG_TRONG_CHU_KY", 5)))]
    Rc.append(_ls(ctx.nk.get("HO_TEN", "..."), szK, True))
    tbl = wx.new_table_at(doc, anchor_el, 2, before)
    avail = page_text_width(doc)
    wL = ctx.pn("RONG_COT_NOI_NHAN", 8) * PT_PER_CM
    wx.table_fixed(tbl, [wL, avail - wL])
    wx.cell_lines(tbl.cell(0, 0), Lc, ctx.font)
    wx.cell_lines(tbl.cell(0, 1), Rc, ctx.font)
    return tbl


# ================= Thiet lap trang =================
def setup_doc(doc, ctx):
    font = ctx.font
    st = doc.styles["Normal"]
    wx.style_font(st, font, ctx.pn("CO_CHU", 14))
    pf = st.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    wx.set_line(pf, "1")
    for sec in doc.sections:
        if sec.orientation != WD_ORIENT.LANDSCAPE:
            sec.page_width, sec.page_height = Cm(21), Cm(29.7)
            sec.top_margin = Mm(ctx.pn("LE_TREN", 20))
            sec.bottom_margin = Mm(ctx.pn("LE_DUOI", 20))
            sec.left_margin = Mm(ctx.pn("LE_TRAI", 30))
            sec.right_margin = Mm(ctx.pn("LE_PHAI", 15))
            sec.gutter = 0
        sec.header_distance = Mm(ctx.pn("KC_DAU_TRANG", 10))
    wx.page_number_header(doc.sections[0], font, ctx.pn("CO_SO_TRANG", 13))
    for name in ("Footnote Text", "footnote text"):
        try:
            wx.style_font(doc.styles[name], font, ctx.pn("CO_CHU_THICH", 10))
            break
        except KeyError:
            pass


# ================= 1. Tao van ban moi =================
def build_new(ctx, info, template=None):
    """info: so, ngay, thang, nam, trich_yeu (list), kinh_gui (list), noi_dung (str), noi_nhan (list)"""
    doc = Document(template) if template else Document()
    body = doc.element.body
    for el in list(body):
        if el.tag != qn("w:sectPr"):
            body.remove(el)
    setup_doc(doc, ctx)
    ty = [t.strip() for t in info.get("trich_yeu", []) if t.strip()] or ["..."]
    sect = body.find(qn("w:sectPr"))
    build_header(doc, ctx, sect, True, info.get("so", ""), info.get("ngay", ""), info.get("thang", ""),
                 info.get("nam", ""), ty if ctx.is_cv else [])
    w = Writer(doc, ctx)
    if not ctx.is_cv:
        add_title(w, ctx, ty)
    kg = ctx.loai.get("KINH_GUI", "")
    if kg:
        add_kinh_gui(w, ctx, kg, info.get("kinh_gui", []))
    add_body(w, ctx, info.get("noi_dung") or tokens(ctx, ctx.loai.get("KHUNG", "")))
    w.add("", LEFT, line="1")
    nn = info.get("noi_nhan") or default_noi_nhan(ctx)
    build_sig(doc, ctx, sect, True, nn)
    p = doc.add_paragraph()  # doan cuoi sau bang (bat buoc)
    wx.fmt_par(p, LEFT, 0, 0, "1")
    return doc


# ================= 2. Dinh dang van ban co san =================
def find_blocks(doc):
    items = wx.body_items(doc)
    header = None
    for kind, obj in items:
        if kind == "t":
            header = obj
            break
        if wx.clean(obj.text):
            break
    sig = None
    for kind, obj in items:
        if kind == "t" and obj is not header and (header is None or obj._tbl is not header._tbl):
            if "nơi nhận" in wx.table_text(obj).lower():
                sig = obj
                break
    return items, header, sig


def is_roman_head(t):
    m = re.match(r"^([IVXL]{1,5})\.", t)
    return bool(m) and t == t.upper()


def format_body(doc, ctx):
    items, header, sig = find_blocks(doc)
    font = ctx.font
    sz = ctx.pn("CO_CHU", 14)
    bf, af, gd = ctx.pn("CACH_TRUOC", 6), ctx.pn("CACH_SAU", 0), ctx.pv("GIAN_DONG")
    ind = ctx.pn("LUI_DAU_DONG", 1)
    sz_ty = ctx.pn("CO_TRICH_YEU", 14)
    dam_lm = ctx.py("DAM_DE_MUC_LA_MA")
    ten_loai = {x.get("TEN", "").upper() for x in ctx.s["loai"]}
    st, seen_ten, kg_seen, n, after_sig = 0, False, False, 0, False
    kg_list = False

    def runs_font(p, size=None, bold=None):
        for r in p.runs:
            wx.font_run(r, font, size, bold)

    for kind, obj in items:
        if kind == "t":
            if sig is not None and obj._tbl is sig._tbl:
                after_sig = True
            for p in wx.iter_paragraphs_el(obj._tbl, obj._parent):
                runs_font(p)
            continue
        p = obj
        if after_sig:
            runs_font(p)
            continue
        t = wx.clean(p.text)
        al = p.alignment
        if n <= 3 and t.lower().startswith(("kính gửi", "kính trình")):
            restyle_kg(p, ctx, True)
            kg_seen = kg_list = not t.rstrip().endswith(".")
            continue
        if kg_list and t.startswith("-"):
            restyle_kg(p, ctx, False)
            kg_list = not t.rstrip().endswith(".")
            continue
        kg_list = False
        if st == 0:
            if not t:
                runs_font(p)
            elif t in ten_loai:
                runs_font(p, ctx.pn("CO_TEN_LOAI", 14), True)
                p.alignment = CENTER
                seen_ten = True
            elif t.startswith("---"):
                runs_font(p)
            elif t.lower().startswith(("kính gửi", "kính trình")):
                restyle_kg(p, ctx, True)
                kg_seen = True
            elif kg_seen and t.startswith("-"):
                restyle_kg(p, ctx, False)
            elif al == CENTER:
                runs_font(p, sz_ty if seen_ten else None)
            else:
                st = 1
        if st == 1:
            n += 1
            runs_font(p, sz)
            pf = p.paragraph_format
            pf.space_before = Pt(bf)
            pf.space_after = Pt(af)
            if al not in (CENTER, RIGHT):
                p.alignment = JUSTIFY
                pf.left_indent = Pt(0)
                pf.right_indent = Pt(0)
                pf.first_line_indent = Cm(ind)
            wx.set_line(pf, gd)
            if dam_lm and is_roman_head(t):
                for r in p.runs:
                    r.font.bold = True
    return n


def format_footnotes(doc, ctx):
    from lxml import etree
    part = None
    for rel in doc.part.rels.values():
        if rel.reltype.endswith("/footnotes"):
            part = rel.target_part
    if part is None:
        return 0
    root = part.element if hasattr(part, "element") else etree.fromstring(part.blob)
    W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
    n = 0
    for fn in root.iter(W + "footnote"):
        if fn.get(W + "type") in ("separator", "continuationSeparator", "continuationNotice"):
            continue
        n += 1
        for p in fn.iter(W + "p"):
            from docx.text.paragraph import Paragraph
            para = Paragraph(p, None)
            wx.fmt_par(para, JUSTIFY, 0, 0, "1")
            for r in para.runs:
                is_ref = r._r.find(W + "footnoteRef") is not None
                wx.font_run(r, ctx.font, None if is_ref else ctx.pn("CO_CHU_THICH", 10))
    if not hasattr(part, "element"):
        part._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
    return n


# --- doc lai thong tin tieu de, noi nhan ---
def parse_header(text):
    so, d, m, y = "", "", "", ""
    t = text.replace("\n", " ")
    mm = re.search(r"S[ốỐ]\s*:?\s*([0-9]*)", t, re.I)
    if mm:
        so = mm.group(1)
    mm = re.search(r"ng[àÀ]y\s*([0-9]*)\s*th[áÁ]ng\s*([0-9]*)\s*n[ăĂ]m\s*([0-9]{4})", t, re.I)
    if mm:
        d, m, y = mm.groups()
    return so, d, m, y


def collect_ty_cv(tbl):
    out, after = [], False
    for row in tbl.rows:
        cell = row.cells[0]
        for p in cell.paragraphs:
            s = wx.clean(p.text)
            if after:
                if s and s != "*" and s != s.upper():
                    s2 = re.sub(r"^(V/v|về việc)\s*", "", s, flags=re.I).strip()
                    out.append(s2)
            elif s[:2].lower() == "số":
                after = True
    return out


def collect_noi_nhan(tbl):
    out, after = [], False
    for p in tbl.rows[0].cells[0].paragraphs:
        for s in p.text.split("\n"):
            s = wx.clean(s)
            if after:
                if s:
                    out.append(s)
            elif "nơi nhận" in s.lower():
                after = True
    return out


def format_doc(doc, ctx, lam_trang=True, lam_tieu_de=False, lam_chu_ky=False):
    """Tra ve thong bao ket qua (list)."""
    msgs = []
    if lam_trang:
        setup_doc(doc, ctx)
        msgs.append("Khổ giấy A4, lề, số trang (từ trang 2), phông chữ.")
    if lam_tieu_de:
        items, header, sig = find_blocks(doc)
        today = datetime.date.today()
        if header is not None:
            so, d, m, y = parse_header(wx.table_text(header))
            ty = collect_ty_cv(header) if ctx.is_cv else []
            anchor = header._tbl
            build_header(doc, ctx, anchor, True, so, d, m, y, (ty or ["..."]) if ctx.is_cv else [])
            anchor.getparent().remove(anchor)
            msgs.append("Dựng lại tiêu đề (giữ số %s, ngày %s/%s/%s)." % (so or "...", d or "...", m or "...", y or "..."))
        else:
            first = doc.element.body[0]
            build_header(doc, ctx, first, True, "", "", str(today.month), str(today.year),
                         ["..."] if ctx.is_cv else [])
            msgs.append("Chèn tiêu đề mới ở đầu văn bản (chưa có số, ngày).")
    if lam_chu_ky:
        items, header, sig = find_blocks(doc)
        if sig is not None:
            nn = collect_noi_nhan(sig) or default_noi_nhan(ctx)
            anchor = sig._tbl
            build_sig(doc, ctx, anchor, True, nn)
            anchor.getparent().remove(anchor)
            msgs.append("Dựng lại khối nơi nhận - chữ ký (%s)." % ctx.nk.get("HO_TEN", "..."))
        else:
            sect = doc.element.body.find(qn("w:sectPr"))
            build_sig(doc, ctx, sect, True, default_noi_nhan(ctx))
            p = doc.add_paragraph()
            msgs.append("Chưa có khối chữ ký: đã thêm khối mới ở cuối văn bản.")
    if lam_trang:
        n = format_body(doc, ctx)
        msgs.append("%d đoạn nội dung: cỡ chữ, giãn dòng, lùi đầu dòng, căn đều." % n)
        k = format_footnotes(doc, ctx)
        if k:
            msgs.append("%d chú thích cuối trang." % k)
    msgs += ctx.warnings
    return msgs


# ================= 3. Phu luc =================
def roman(n):
    out = ""
    for v, s in ((10, "X"), (9, "IX"), (5, "V"), (4, "IV"), (1, "I")):
        while n >= v:
            out += s
            n -= v
    return out


def add_phu_luc(doc, ctx):
    from docx.enum.text import WD_BREAK
    n = sum(1 for p in doc.paragraphs if wx.clean(p.text).lower().startswith("phụ lục")) + 1
    lbl = "Phụ lục " + (roman(n) if ctx.pv("PHU_LUC_SO").upper() == "I" else "%02d" % n)
    sz = ctx.pn("CO_CHU", 14)
    w = Writer(doc, ctx)
    p = doc.add_paragraph()
    p.add_run().add_break(WD_BREAK.PAGE)
    w.add(lbl, CENTER, sz, True, False, 0, 0, "1")
    w.add("...", CENTER, sz, True, False, 0, 0, "1")
    kt = "(Kèm theo %s số %s, ngày ... tháng ... năm %d của %s)" % (
        ctx.loai.get("TEN", ""), ky_hieu(ctx, "...", ctx.is_cv), datetime.date.today().year, ctx.cq.get("TEN_DAY_DU", ""))
    w.add(kt, CENTER, sz, False, True, 0, 0, "1")
    ke = ctx.pv("KIEU_KE_TRICH_YEU")
    if "KENGANG" in ke.upper():
        w.ke(3 * PT_PER_CM)
    elif ke:
        w.add(ke, CENTER, sz, False, False, 0, 6, "1")
    w.add("", LEFT, sz)
    return lbl
