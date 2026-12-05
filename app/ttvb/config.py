"""Cau hinh: co quan, nguoi ky, loai van ban, thong so the thuc theo khoi."""
import copy
import json
import os
import re

from . import defaults as D

CQ_KEYS = ["MA", "KHOI", "DONG_TREN", "TEN", "KY_HIEU", "DIA_DANH", "TEN_DAY_DU", "TAP_THE", "CHUC_VU_DAU", "LUU"]
NK_KEYS = ["MA_CQ", "HO_TEN", "CHUC_VU", "HT_MAC_DINH"]
LOAI_KEYS = ["KHOI", "TEN", "VIET_TAT", "KINH_GUI", "HIEN_TEN_LOAI", "NOI_NHAN_DAU", "KHUNG"]

CQ_LABELS = ["Mã", "Khối", "Dòng trên (cấp trên/chủ quản)", "Tên cơ quan", "Ký hiệu", "Địa danh",
             "Tên đầy đủ", "Tập thể lãnh đạo", "Chức vụ người đứng đầu", "Dòng lưu"]
NK_LABELS = ["Mã cơ quan", "Họ và tên", "Chức vụ", "Hình thức mặc định (TT, TM, KT, TMKT, TL, TUQ, Q)"]
LOAI_LABELS = ["Khối", "Tên loại", "Viết tắt", "Kính gửi/Kính trình", "Có tên loại (CÓ/KHÔNG)",
               "Dòng đầu nơi nhận", "Khung nội dung"]

HT_LABELS = ["Tự động (theo chức vụ)", "Ký trực tiếp / phụ trách", "Thay mặt tập thể (T/M, TM.)",
             "Ký thay (K/T, KT.)", "Thay mặt + ký thay (TM. KT.)", "Thừa lệnh (T/L, TL.)",
             "Thừa ủy quyền (TUQ.)", "Quyền (Q.)"]

PROFILE_DESC = {k: desc for k, desc, _a, _b in D.PROFILE}
PROFILE_ORDER = [k for k, *_ in D.PROFILE]


def app_dir():
    base = os.environ.get("APPDATA") or os.path.join(os.path.expanduser("~"), ".config")
    p = os.path.join(base, "TheThucVB")
    os.makedirs(p, exist_ok=True)
    return p


def config_path():
    return os.path.join(app_dir(), "cauhinh.json")


def default_settings():
    prof = {"DANG": {}, "NN": {}}
    for k, _d, a, b in D.PROFILE:
        prof["DANG"][k] = a
        prof["NN"][k] = b
    return {
        "profiles": prof,
        "cq": [dict(zip(CQ_KEYS, r)) for r in D.CQ],
        "nk": [dict(zip(NK_KEYS, r)) for r in D.NK],
        "loai": [dict(zip(LOAI_KEYS, r)) for r in D.LOAI],
        "chon": {"cq": 0, "loai": "", "nk": -1, "ht": 0},
    }


def _fix(s):
    """Bo sung khoa thieu (khi file cau hinh cu)."""
    d = default_settings()
    for k in ("profiles", "cq", "nk", "loai", "chon"):
        if k not in s:
            s[k] = d[k]
    for code, pd in s["profiles"].items():
        for key in PROFILE_ORDER:
            pd.setdefault(key, d["profiles"].get(code, d["profiles"]["NN"]).get(key, ""))
    for lst, keys in ((s["cq"], CQ_KEYS), (s["nk"], NK_KEYS), (s["loai"], LOAI_KEYS)):
        for row in lst:
            for k in keys:
                row.setdefault(k, "")
    return s


def load(path=None):
    path = path or config_path()
    if os.path.exists(path):
        with open(path, encoding="utf-8") as f:
            return _fix(json.load(f))
    s = default_settings()
    save(s, path)
    return s


def save(s, path=None):
    path = path or config_path()
    tmp = path + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(s, f, ensure_ascii=False, indent=1)
    os.replace(tmp, path)


def import_thietdat(docx_path):
    """Doc file ThietDat.docx cua add-in (4 bang) thanh cau hinh."""
    from docx import Document
    doc = Document(docx_path)
    if len(doc.tables) < 4:
        raise ValueError("File thiết đặt phải có đủ 4 bảng: thông số, cơ quan, người ký, loại văn bản.")

    def cell_text(c):
        return "\n".join(p.text for p in c.paragraphs).strip()

    def rows(t):
        out = []
        for r in t.rows[1:]:
            vals = [cell_text(c) for c in r.cells]
            if vals and vals[0] and not vals[0].startswith("#"):
                out.append(vals)
        return out

    t1 = doc.tables[0]
    head = [cell_text(c).upper() for c in t1.rows[0].cells]
    prof = {}
    for ci in range(2, len(head)):
        if head[ci]:
            prof[head[ci]] = {}
    for vals in rows(t1):
        key = vals[0].upper()
        for ci in range(2, len(head)):
            if head[ci]:
                prof[head[ci]][key] = vals[ci] if ci < len(vals) else ""
    s = {
        "profiles": prof,
        "cq": [dict(zip(CQ_KEYS, v + [""] * len(CQ_KEYS))) for v in rows(doc.tables[1])],
        "nk": [dict(zip(NK_KEYS, v + [""] * len(NK_KEYS))) for v in rows(doc.tables[2])],
        "loai": [dict(zip(LOAI_KEYS, v + [""] * len(LOAI_KEYS))) for v in rows(doc.tables[3])],
        "chon": {"cq": 0, "loai": "", "nk": -1, "ht": 0},
    }
    return _fix(s)


# ---------------- Tien ich ----------------
def is_yes(v):
    return (v or "").strip().upper() in ("CÓ", "CO", "C", "YES", "Y", "1", "TRUE", "X")


def num(v, dflt):
    v = (v or "").strip().lower().replace("pt", "").replace(",", ".")
    m = re.search(r"-?\d+(\.\d+)?", v)
    return float(m.group(0)) if m else dflt


def lines(v):
    return [x for x in (v or "").replace("\r", "\n").split("\n")]


def join_lines(v):
    return " ".join(x.strip() for x in lines(v) if x.strip())


def in_khoi(field, code):
    return any(x.strip().upper() == code.upper() for x in re.split(r"[,;]", field or "") if x.strip())


class Ctx:
    """Lua chon hien tai: co quan, loai van ban, nguoi ky, hinh thuc ky."""

    def __init__(self, s, cq, loai, nk, ht=0):
        self.s = s
        self.cq = cq or {}
        self.loai = loai or {}
        self.nk = nk or {}
        self.ht = ht
        self.warnings = []

    @property
    def khoi(self):
        return (self.cq.get("KHOI") or "").strip().upper()

    def pv(self, key):
        return (self.s["profiles"].get(self.khoi) or {}).get(key.upper(), "")

    def pn(self, key, dflt):
        return num(self.pv(key), dflt)

    def py(self, key):
        return is_yes(self.pv(key))

    @property
    def font(self):
        return self.pv("FONT") or "Times New Roman"

    @property
    def is_cv(self):
        return not is_yes(self.loai.get("HIEN_TEN_LOAI"))


def loai_for(s, cq):
    k = (cq.get("KHOI") or "").strip().upper()
    return [x for x in s["loai"] if in_khoi(x.get("KHOI"), k)]


def nk_for(s, cq):
    return [x for x in s["nk"] if (x.get("MA_CQ") or "").strip().upper() == (cq.get("MA") or "").strip().upper()]
