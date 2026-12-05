"""Ra loi quy uoc va sua nhanh tren file .docx."""
import copy
import re

from docx.enum.text import WD_COLOR_INDEX
from docx.oxml.ns import qn
from docx.shared import RGBColor
from docx.text.paragraph import Paragraph
from docx.text.run import Run

from . import wx

RED = RGBColor(0xFF, 0x00, 0x00)
BLUE = RGBColor(0x00, 0x00, 0xFF)
AUTHOR = "Thể thức VB"

DOC_NAMES = ["Nghị quyết", "Quyết định", "Kết luận", "Chỉ thị", "Quy định", "Hướng dẫn", "Công văn", "Kế hoạch",
             "Thông báo", "Báo cáo", "Tờ trình", "Nghị định", "Thông tư", "Chương trình", "Đề án", "Quy chế"]
COUNT_NOUNS = ["đồng chí", "đảng viên", "chi bộ", "hội nghị", "văn bản", "báo cáo", "hồ sơ", "cơ quan", "đơn vị",
               "thôn", "tổ chức", "lượt", "người", "cuộc", "lớp", "trường hợp"]
NOISE = ["hết sức", "vô cùng", "cực kỳ", "nỗ lực hết mình", "áp lực", "vất vả", "không quản ngại",
         "rất quan trọng và cấp bách", "đặc biệt xuất sắc"]
CAP_PAIRS = [("Ban thường vụ", "Ban Thường vụ"), ("Ban Thường Vụ", "Ban Thường vụ"),
             ("Ban chấp hành", "Ban Chấp hành"), ("Ban Chấp Hành", "Ban Chấp hành"),
             ("Đảng Ủy", "Đảng ủy"), ("Đảng Uỷ", "Đảng ủy"), ("các Chi bộ", "các chi bộ"),
             ("Mặt trận tổ quốc", "Mặt trận Tổ quốc"), ("Ủy ban kiểm tra", "Ủy ban Kiểm tra"),
             ("Ban xây dựng Đảng", "Ban Xây dựng Đảng"), ("nhân dân", None)]
CAP_PAIRS = [x for x in CAP_PAIRS if x[1]]

OLD_TONE = {  # dau kieu cu -> kieu moi
    "oà": "òa", "oá": "óa", "oả": "ỏa", "oã": "õa", "oạ": "ọa",
    "oè": "òe", "oé": "óe", "oẻ": "ỏe", "oẽ": "õe", "oẹ": "ọe",
    "uỳ": "ùy", "uý": "úy", "uỷ": "ủy", "uỹ": "ũy", "uỵ": "ụy",
    "OÀ": "ÒA", "OÁ": "ÓA", "OẢ": "ỎA", "OÃ": "ÕA", "OẠ": "ỌA",
    "OÈ": "ÒE", "OÉ": "ÓE", "OẺ": "ỎE", "OẼ": "ÕE", "OẸ": "ỌE",
    "UỲ": "ÙY", "UÝ": "ÚY", "UỶ": "ỦY", "UỸ": "ŨY", "UỴ": "ỤY",
    "Uỳ": "Ùy", "Uý": "Úy", "Uỷ": "Ủy", "Uỹ": "Ũy", "Uỵ": "Ụy",
}
# chi ap dung khi cum nguyen am o cuoi tu va khong dung sau q (qu-)
TONE_RE = re.compile(r"(?<![qQ\w])(\w*?)(?<![qQ])(" + "|".join(map(re.escape, OLD_TONE)) + r")(?!\w)")


# ---------------- Tien ich run ----------------
def _simple(r):
    return all(ch.tag in (qn("w:rPr"), qn("w:t")) for ch in r)


def para_runs(p):
    """Cac run truc tiep cua doan va vi tri ky tu."""
    out, pos = [], 0
    for r_el in p._p.findall(qn("w:r")):
        r = Run(r_el, p)
        t = r.text
        out.append((r, pos, pos + len(t)))
        pos += len(t)
    return out


def para_text(p):
    return "".join(r.text for r, _a, _b in para_runs(p))


def _split(r, k):
    """Tach run r tai vi tri k -> (truoc, sau). Chi voi run chi co chu."""
    t = r.text
    new = copy.deepcopy(r._r)
    r._r.addnext(new)
    r.text = t[:k]
    r2 = Run(new, r._parent)
    r2.text = t[k:]
    return r, r2


def isolate(p, start, end):
    """Tra ve danh sach run phu dung [start, end); None neu khong tach duoc."""
    if end <= start:
        return None
    runs = para_runs(p)
    for r, a, b in runs:
        if a < start < b or a < end < b:
            if not _simple(r._r):
                return None
    for r, a, b in runs:
        if a < start < b:
            _split(r, start - a)
            break
    for r, a, b in para_runs(p):
        if a < end < b:
            _split(r, end - a)
            break
    res = [r for r, a, b in para_runs(p) if a >= start and b <= end and b > a]
    return res or None


def all_paragraphs(doc):
    out = []
    for el in doc.element.body.iter(qn("w:p")):
        out.append(Paragraph(el, doc._body))
    return out


def body_paragraph_set(doc):
    """Doan nam giua bang tieu de va bang chu ky (de bo qua dau cach trong tieu de)."""
    from .engine import find_blocks
    items, header, sig = find_blocks(doc)
    keep, started = [], header is None
    for kind, obj in items:
        if kind == "t":
            if header is not None and obj._tbl is header._tbl:
                started = True
                continue
            if sig is not None and obj._tbl is sig._tbl:
                break
            if started:
                keep.extend(obj._tbl.iter(qn("w:p")))
            continue
        if started:
            keep.append(obj._p)
    # giu tham chieu (keep) de id() on dinh trong suot qua trinh ra soat
    return keep, header, sig


# ---------------- Quy tac ----------------
def rules(ctx):
    """(nhom, regex, ghi chu, ham sua hoac None, chi phan noi dung)"""
    R = []

    def fix_quote(m, text):
        prev = text[m.start() - 1] if m.start() > 0 else " "
        opens = " (\t [{-/–—\n"
        if m.group(0) == '"':
            return "“" if prev in opens else "”"
        return "‘" if prev in opens else "’"

    R.append(("Ngoặc kép", re.compile(r'"'), "dùng ngoặc kép cong “...”.", fix_quote, True))
    R.append(("Dấu nháy", re.compile(r"'"), "dùng dấu nháy cong ’ (VD 08h00’).", fix_quote, True))
    R.append(("Dấu thanh", TONE_RE, "đặt dấu kiểu mới (ủy, hòa, khỏe...).",
              lambda m, t: m.group(1) + OLD_TONE[m.group(2)], False))
    R.append(("Dấu cách", re.compile(r"(?<=\S)  +(?=\S)"), "thừa dấu cách.", lambda m, t: " ", True))
    R.append(("Dấu cách", re.compile(r" +(?=[,;)])"), "không để dấu cách trước dấu , ; ).", lambda m, t: "", False))
    R.append(("Dấu cách", re.compile(r"(?<=\() +"), "không để dấu cách sau ngoặc mở.", lambda m, t: "", False))
    R.append(("Số, ký hiệu", re.compile(r"(?<=[Ss]ố )(\d+) +(?=[-/])|(?<=[Ss]ố: )(\d+) +(?=[-/])"),
              "số và ký hiệu viết liền (VD “Số 256-CV/ĐU”).", lambda m, t: m.group(1) or m.group(2), False))
    R.append(("Viện dẫn", re.compile(r"\b(" + "|".join(DOC_NAMES) + r") (?=\d+[-/])", re.I),
              "thiếu chữ “số” trước số, ký hiệu văn bản.", lambda m, t: m.group(1) + " số ", False))
    for a, b in CAP_PAIRS:
        R.append(("Viết hoa", re.compile(r"\b" + re.escape(a) + r"\b"), "viết “%s”." % b,
                  (lambda bb: (lambda m, t: bb))(b), False))
    if True:
        R.append(("Số lượng", re.compile(r"(?<![\d,.])\b([1-9]) (?=(" + "|".join(COUNT_NOUNS) + r")\b)", re.I),
                  "số dưới 10 viết thêm 0 (VD “06 hội nghị”).", lambda m, t: "0" + m.group(1) + " ", False))
    if True:
        R.append(("Văn phong", re.compile(r"\b(" + "|".join(map(re.escape, NOISE)) + r")\b", re.I),
                  "từ cảm tính; thay bằng sự việc, số liệu cụ thể.", None, False))
    R.append(("Lặp từ", re.compile(r"\b(\w+) \1\b"), "kiểm tra từ bị lặp.", None, False))
    return R


SAFE_FIX = {"Ngoặc kép", "Dấu nháy", "Dấu thanh", "Dấu cách", "Số, ký hiệu", "Viết hoa"}

# Nhom loi (dung cho o tich tren giao dien)
GROUP_OF = {"Ngoặc kép": "ngoac", "Dấu nháy": "ngoac", "Dấu thanh": "dauthanh", "Dấu cách": "daucach",
            "Số, ký hiệu": "sokyhieu", "Viết hoa": "viethoa", "Viện dẫn": "viendan", "Số lượng": "so0",
            "Văn phong": "vanphong", "Lặp từ": "laptu", "Kết thúc": "ketthuc", "Nơi nhận": "noinhan",
            "Phông chữ": "phong"}
FIX_GROUPS = [("ngoac", "Ngoặc kép, dấu nháy thẳng → cong “ ” ’"),
              ("dauthanh", "Dấu thanh kiểu cũ (uỷ, hoà → ủy, hòa)"),
              ("daucach", "Dấu cách thừa, cách trước dấu , ; )"),
              ("sokyhieu", "Số, ký hiệu viết liền (Số 25 -BC → Số 25-BC)"),
              ("viethoa", "Viết hoa thường gặp (Ban thường vụ → Ban Thường vụ)")]
CHECK_GROUPS = [("viendan", "Viện dẫn văn bản thiếu chữ “số”"),
                ("so0", "Số dưới 10 chưa thêm 0 (3 hội nghị → 03)"),
                ("vanphong", "Từ ngữ cảm tính (hết sức, vô cùng...)"),
                ("laptu", "Từ bị lặp (tốt tốt)"),
                ("ketthuc", "Nội dung kết thúc bằng “./.”"),
                ("noinhan", "Dấu câu các dòng nơi nhận"),
                ("phong", "Phông chữ không đúng")]


def _comment(doc, runs, text):
    try:
        doc.add_comment(runs, text=text, author=AUTHOR, initials="TT")
        return True
    except Exception:
        for r in runs:
            r.font.highlight_color = WD_COLOR_INDEX.YELLOW
        return False


def check(doc, ctx, mode="danh_dau", fix=None, kiem=None):
    """
    mode: 'danh_dau' = chi nhan xet + to vang;
          'sua_danh_dau' = sua nhom an toan theo quy uoc (chu sai do gach ngang + chu sua xanh) + nhan xet phan con lai;
          'sua_thang' = sua thang nhom an toan, nhan xet phan con lai.
    fix: tap nhom duoc tu sua (None = theo mode); kiem: tap nhom duoc ghi nhan xet (None = tat ca).
    Tra ve (danh sach phat hien, so cho da sua).
    """
    all_groups = set(GROUP_OF.values())
    if fix is None:
        fix = set() if mode == "danh_dau" else {g for c, g in GROUP_OF.items() if c in SAFE_FIX}
    if kiem is None:
        kiem = all_groups
    fix, kiem = set(fix), set(kiem)
    marking = mode != "sua_thang"
    keep, header, sig = body_paragraph_set(doc)
    body_ids = {id(e) for e in keep}
    findings, nfix = [], 0
    rs = rules(ctx)
    paras = all_paragraphs(doc)
    for p in paras:
        in_body = id(p._p) in body_ids
        text = para_text(p)
        if not text.strip():
            continue
        hits = []
        for cat, rx, note, fixfn, body_only in rs:
            if body_only and not in_body:
                continue
            for m in rx.finditer(text):
                if m.end() <= m.start():
                    continue
                rep = fixfn(m, text) if fixfn else None
                hits.append((m.start(), m.end(), cat, note, rep))
        # bo trung lap, xu ly tu cuoi doan len dau
        hits.sort(key=lambda h: (h[0], -h[1]))
        clean_hits, last_end = [], -1
        for h in hits:
            if h[0] >= last_end:
                clean_hits.append(h)
                last_end = h[1]
        for a, b, cat, note, rep in reversed(clean_hits):
            wrong = text[a:b]
            g = GROUP_OF.get(cat, "")
            do_fix = rep is not None and cat in SAFE_FIX and g in fix
            if not do_fix and g not in kiem:
                continue
            findings.append({"nhom": cat, "sai": wrong, "sua": rep, "ghi_chu": note,
                             "doan": text.strip()[:120], "da_sua": False})
            runs = isolate(p, a, b)
            if runs is None:
                continue
            findings[-1]["da_sua"] = do_fix
            if do_fix and not marking:
                runs[0].text = rep
                for r in runs[1:]:
                    r._r.getparent().remove(r._r)
                nfix += 1
            elif do_fix:
                for r in runs:
                    r.font.color.rgb = RED
                    r.font.strike = True
                if rep:
                    new = copy.deepcopy(runs[-1]._r)
                    runs[-1]._r.addnext(new)
                    nr = Run(new, p)
                    nr.text = rep
                    nr.font.strike = False
                    nr.font.color.rgb = BLUE
                nfix += 1
            else:
                msg = "[TT] %s: %s" % (cat, note)
                if rep is not None and rep.strip() and rep.strip() not in note:
                    msg += " Đề xuất: “%s”." % rep
                _comment(doc, runs, msg)

    # Ket thuc va noi nhan
    from .engine import find_blocks
    items, header, sig = find_blocks(doc)
    ket = ctx.pv("KET_THUC")
    if sig is not None and ("ketthuc" in kiem or "noinhan" in kiem):
        last = None
        for kind, obj in items:
            if kind == "t" and obj._tbl is sig._tbl:
                break
            if kind == "p" and wx.clean(obj.text):
                last = obj
        if "ketthuc" in kiem and ket and last is not None and not wx.clean(last.text).endswith(ket):
            findings.append({"nhom": "Kết thúc", "sai": wx.clean(last.text)[-20:], "sua": None,
                             "ghi_chu": "nội dung kết thúc bằng “%s”." % ket, "doan": wx.clean(last.text)[:120]})
            if last.runs:
                _comment(doc, [last.runs[-1]], "[TT] Kết thúc: nội dung văn bản kết thúc bằng “%s”." % ket)
        cell = sig.rows[0].cells[0]
        lines_, after = [], False
        for p in cell.paragraphs:
            for t in p.text.split("\n"):
                t = wx.clean(t)
                if after and t:
                    lines_.append((p, t))
                elif "nơi nhận" in t.lower():
                    after = True
        for i, (p, t) in enumerate(lines_):
            errs = []
            if i < len(lines_) - 1 and not t.endswith(";"):
                errs.append("mỗi dòng kết thúc bằng dấu “;”")
            if i == len(lines_) - 1 and not t.endswith("."):
                errs.append("dòng cuối (Lưu) kết thúc bằng dấu “.”")
            if not t.startswith("-"):
                errs.append("mỗi dòng bắt đầu bằng “- ”")
            if "noinhan" not in kiem:
                errs = []
            for e in errs:
                findings.append({"nhom": "Nơi nhận", "sai": t, "sua": None, "ghi_chu": e + ".", "doan": t})
            if errs and p.runs:
                _comment(doc, p.runs, "[TT] Nơi nhận: " + "; ".join(errs) + ".")

    # Phong chu
    fn = ctx.font
    bad = 0
    if "phong" not in kiem:
        return findings, nfix
    for p in all_paragraphs(doc):
        for r in p.runs:
            if r.text.strip() and r.font.name and r.font.name != fn:
                bad += 1
                break
    if bad:
        findings.append({"nhom": "Phông chữ", "sai": "", "sua": None,
                         "ghi_chu": "%d đoạn có chữ không phải %s (dùng “Định dạng” để sửa)." % (bad, fn), "doan": ""})
    return findings, nfix
