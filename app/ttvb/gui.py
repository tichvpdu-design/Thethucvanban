"""Giao dien phan mem The thuc van ban (tkinter)."""
import datetime
import json
import os
import subprocess
import sys
import traceback
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, simpledialog

from . import config as C
from . import engine, raloi

APP_TITLE = "Thể thức văn bản"
VERSION = "1.0.0"


def open_path(p):
    try:
        if sys.platform.startswith("win"):
            os.startfile(p)  # noqa
        elif sys.platform == "darwin":
            subprocess.Popen(["open", p])
        else:
            subprocess.Popen(["xdg-open", p])
    except Exception as e:
        messagebox.showerror(APP_TITLE, "Không mở được: %s\n%s" % (p, e))


def out_name(path, suffix):
    base, ext = os.path.splitext(path)
    p = base + suffix + ".docx"
    k = 2
    while os.path.exists(p):
        p = "%s%s_%d.docx" % (base, suffix, k)
        k += 1
    return p


def save_doc(doc, path):
    try:
        doc.save(path)
        return True
    except PermissionError:
        messagebox.showerror(APP_TITLE, "Không ghi được file:\n%s\n\nFile đang mở trong Word? Hãy đóng file rồi thử lại." % path)
    return False


def load_docx(path):
    from docx import Document
    if path.lower().endswith(".doc"):
        raise ValueError("Phần mềm chỉ đọc được file .docx.\nVới file .doc: mở bằng Word, chọn File > Save As > Word Document (*.docx).")
    return Document(path)


class TextBox(ttk.Frame):
    def __init__(self, master, height=3, width=60, **kw):
        super().__init__(master)
        self.t = tk.Text(self, height=height, width=width, wrap="word", undo=True, font=("Times New Roman", 12), **kw)
        sb = ttk.Scrollbar(self, command=self.t.yview)
        self.t.configure(yscrollcommand=sb.set)
        self.t.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")

    def get(self):
        return self.t.get("1.0", "end-1c")

    def set(self, v):
        self.t.delete("1.0", "end")
        self.t.insert("1.0", v or "")

    def lines(self):
        return [x for x in self.get().split("\n") if x.strip()]

    def enable(self, on):
        self.t.configure(state="normal" if on else "disabled", background="white" if on else "#eeeeee")


# ======================= Bang sua du lieu =======================
class RowEditor(ttk.Frame):
    """Danh sach dong (dict) + o sua chi tiet."""

    def __init__(self, master, rows, keys, labels, multiline=(), show=None, on_change=None):
        super().__init__(master)
        self.rows, self.keys, self.labels = rows, keys, labels
        self.multiline = set(multiline)
        self.show = show or keys[:4]
        self.on_change = on_change
        self.cur = None
        left = ttk.Frame(self)
        left.pack(side="left", fill="both", expand=True)
        self.tv = ttk.Treeview(left, columns=self.show, show="headings", selectmode="browse")
        for k in self.show:
            self.tv.heading(k, text=labels[keys.index(k)])
            self.tv.column(k, width=140, stretch=True)
        sb = ttk.Scrollbar(left, command=self.tv.yview)
        self.tv.configure(yscrollcommand=sb.set)
        self.tv.pack(side="left", fill="both", expand=True)
        sb.pack(side="left", fill="y")
        self.tv.bind("<<TreeviewSelect>>", self._select)
        right = ttk.Frame(self, padding=(8, 0))
        right.pack(side="left", fill="both")
        self.w = {}
        for i, (k, lb) in enumerate(zip(keys, labels)):
            ttk.Label(right, text=lb, wraplength=170).grid(row=i, column=0, sticky="nw", pady=2)
            if k in self.multiline:
                e = TextBox(right, height=6 if k == "KHUNG" else 2, width=36)
            else:
                e = ttk.Entry(right, width=40)
            e.grid(row=i, column=1, sticky="we", pady=2)
            self.w[k] = e
        bf = ttk.Frame(right)
        bf.grid(row=len(keys), column=0, columnspan=2, sticky="w", pady=6)
        for txt, cmd in (("Ghi dòng này", self._apply), ("Thêm dòng", self._add), ("Nhân bản", self._dup),
                         ("Xóa dòng", self._del), ("▲", lambda: self._move(-1)), ("▼", lambda: self._move(1))):
            ttk.Button(bf, text=txt, command=cmd).pack(side="left", padx=2)
        self.refresh()

    def refresh(self, sel=None):
        self.tv.delete(*self.tv.get_children())
        for i, r in enumerate(self.rows):
            self.tv.insert("", "end", iid=str(i), values=[C.join_lines(r.get(k, "")) for k in self.show])
        if sel is not None and 0 <= sel < len(self.rows):
            self.tv.selection_set(str(sel))
            self.tv.see(str(sel))

    def _select(self, _e=None):
        s = self.tv.selection()
        if not s:
            return
        self.cur = int(s[0])
        r = self.rows[self.cur]
        for k, e in self.w.items():
            v = r.get(k, "")
            if isinstance(e, TextBox):
                e.set(v)
            else:
                e.delete(0, "end")
                e.insert(0, v)

    def _read(self):
        d = {}
        for k, e in self.w.items():
            d[k] = e.get().strip("\n") if isinstance(e, TextBox) else e.get().strip()
        return d

    def _changed(self):
        if self.on_change:
            self.on_change()

    def _apply(self):
        if self.cur is None:
            return self._add()
        self.rows[self.cur].update(self._read())
        self.refresh(self.cur)
        self._changed()

    def _add(self):
        self.rows.append(self._read())
        self.refresh(len(self.rows) - 1)
        self._select()
        self._changed()

    def _dup(self):
        if self.cur is None:
            return
        self.rows.insert(self.cur + 1, dict(self.rows[self.cur]))
        self.refresh(self.cur + 1)
        self._select()
        self._changed()

    def _del(self):
        if self.cur is None:
            return
        if not messagebox.askyesno(APP_TITLE, "Xóa dòng đang chọn?"):
            return
        del self.rows[self.cur]
        self.cur = None
        self.refresh()
        self._changed()

    def _move(self, d):
        i = self.cur
        if i is None or not (0 <= i + d < len(self.rows)):
            return
        self.rows[i], self.rows[i + d] = self.rows[i + d], self.rows[i]
        self.cur = i + d
        self.refresh(self.cur)
        self._changed()


class ProfileEditor(ttk.Frame):
    """Bang 1: thong so the thuc theo khoi."""

    def __init__(self, master, s, on_change):
        super().__init__(master)
        self.s, self.on_change = s, on_change
        top = ttk.Frame(self)
        top.pack(fill="x")
        ttk.Button(top, text="Thêm khối mới (sao chép từ khối khác)", command=self._add_khoi).pack(side="left")
        ttk.Button(top, text="Xóa khối", command=self._del_khoi).pack(side="left", padx=4)
        ttk.Label(top, text="  Chọn dòng, sửa giá trị bên phải, bấm “Ghi”.").pack(side="left")
        body = ttk.Frame(self)
        body.pack(fill="both", expand=True, pady=4)
        self.tv = ttk.Treeview(body, show="headings", selectmode="browse")
        sb = ttk.Scrollbar(body, command=self.tv.yview)
        self.tv.configure(yscrollcommand=sb.set)
        self.tv.pack(side="left", fill="both", expand=True)
        sb.pack(side="left", fill="y")
        self.tv.bind("<<TreeviewSelect>>", self._select)
        self.right = ttk.Frame(body, padding=(8, 0))
        self.right.pack(side="left", fill="y")
        self.key = None
        self.refresh()

    def codes(self):
        return list(self.s["profiles"].keys())

    def refresh(self):
        cols = ["MA", "Y_NGHIA"] + self.codes()
        self.tv.configure(columns=cols)
        self.tv.heading("MA", text="Mã thông số")
        self.tv.heading("Y_NGHIA", text="Ý nghĩa")
        self.tv.column("MA", width=150, stretch=False)
        self.tv.column("Y_NGHIA", width=360)
        for c in self.codes():
            self.tv.heading(c, text=c)
            self.tv.column(c, width=150)
        self.tv.delete(*self.tv.get_children())
        for k in C.PROFILE_ORDER:
            self.tv.insert("", "end", iid=k, values=[k, C.PROFILE_DESC.get(k, "")] +
                           [self.s["profiles"][c].get(k, "") for c in self.codes()])
        for w in self.right.winfo_children():
            w.destroy()
        self.lbl = ttk.Label(self.right, text="", wraplength=260, font=("Segoe UI", 9, "bold"))
        self.lbl.grid(row=0, column=0, columnspan=2, sticky="w")
        self.desc = ttk.Label(self.right, text="", wraplength=260)
        self.desc.grid(row=1, column=0, columnspan=2, sticky="w", pady=(0, 6))
        self.ent = {}
        for i, c in enumerate(self.codes()):
            ttk.Label(self.right, text=c).grid(row=2 + i, column=0, sticky="w")
            e = ttk.Entry(self.right, width=32)
            e.grid(row=2 + i, column=1, pady=2)
            self.ent[c] = e
        ttk.Button(self.right, text="Ghi", command=self._apply).grid(row=3 + len(self.ent), column=1, sticky="e", pady=6)

    def _select(self, _e=None):
        s = self.tv.selection()
        if not s:
            return
        self.key = s[0]
        self.lbl.configure(text=self.key)
        self.desc.configure(text=C.PROFILE_DESC.get(self.key, ""))
        for c, e in self.ent.items():
            e.delete(0, "end")
            e.insert(0, self.s["profiles"][c].get(self.key, ""))

    def _apply(self):
        if not self.key:
            return
        for c, e in self.ent.items():
            self.s["profiles"][c][self.key] = e.get()
        self.tv.item(self.key, values=[self.key, C.PROFILE_DESC.get(self.key, "")] +
                     [self.s["profiles"][c].get(self.key, "") for c in self.codes()])
        self.on_change()

    def _add_khoi(self):
        name = simpledialog.askstring(APP_TITLE, "Mã khối mới (VD MTTQ):", parent=self)
        if not name:
            return
        name = name.strip().upper()
        if name in self.s["profiles"]:
            messagebox.showwarning(APP_TITLE, "Đã có khối " + name)
            return
        src = simpledialog.askstring(APP_TITLE, "Sao chép thông số từ khối nào? (%s)" % ", ".join(self.codes()),
                                     initialvalue="NN", parent=self)
        src = (src or "NN").strip().upper()
        self.s["profiles"][name] = dict(self.s["profiles"].get(src) or self.s["profiles"]["NN"])
        self.refresh()
        self.on_change()

    def _del_khoi(self):
        name = simpledialog.askstring(APP_TITLE, "Xóa khối nào? (%s)" % ", ".join(self.codes()), parent=self)
        if name and name.strip().upper() in self.s["profiles"] and len(self.s["profiles"]) > 1:
            if messagebox.askyesno(APP_TITLE, "Xóa khối %s?" % name.strip().upper()):
                del self.s["profiles"][name.strip().upper()]
                self.refresh()
                self.on_change()


# ======================= Cua so chinh =======================
class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("%s %s" % (APP_TITLE, VERSION))
        self.geometry("1180x760")
        self.minsize(980, 640)
        try:
            ttk.Style(self).theme_use("vista" if sys.platform.startswith("win") else "clam")
        except tk.TclError:
            pass
        try:
            self.s = C.load()
        except Exception as e:
            messagebox.showerror(APP_TITLE, "File cấu hình lỗi, dùng thiết đặt mặc định.\n%s" % e)
            self.s = C.default_settings()
        self.dirty = False
        self._build_top()
        nb = ttk.Notebook(self)
        nb.pack(fill="both", expand=True, padx=8, pady=(0, 8))
        self.nb = nb
        self._tab_new(nb)
        self._tab_format(nb)
        self._tab_check(nb)
        self._tab_settings(nb)
        self._tab_help(nb)
        self._fill_combos(restore=True)
        self.protocol("WM_DELETE_WINDOW", self._close)

    # ---------- chon co quan / loai / nguoi ky ----------
    def _build_top(self):
        f = ttk.LabelFrame(self, text="Cơ quan ban hành, loại văn bản, người ký", padding=6)
        f.pack(fill="x", padx=8, pady=8)
        self.cb_cq = ttk.Combobox(f, state="readonly", width=46)
        self.cb_loai = ttk.Combobox(f, state="readonly", width=20)
        self.cb_nk = ttk.Combobox(f, state="readonly", width=40)
        self.cb_ht = ttk.Combobox(f, state="readonly", width=28, values=C.HT_LABELS)
        for i, (lb, w) in enumerate((("Cơ quan", self.cb_cq), ("Loại VB", self.cb_loai),
                                     ("Người ký", self.cb_nk), ("Hình thức ký", self.cb_ht))):
            ttk.Label(f, text=lb).grid(row=i // 2, column=(i % 2) * 2, sticky="e", padx=(8, 4), pady=2)
            w.grid(row=i // 2, column=(i % 2) * 2 + 1, sticky="w", pady=2)
        self.lbl_khoi = ttk.Label(f, text="", foreground="#1F4E79")
        self.lbl_khoi.grid(row=0, column=4, rowspan=2, padx=12)
        self.cb_cq.bind("<<ComboboxSelected>>", lambda e: self._on_cq())
        for w in (self.cb_loai, self.cb_nk, self.cb_ht):
            w.bind("<<ComboboxSelected>>", lambda e: self._on_sel())

    def _fill_combos(self, restore=False):
        ch = self.s.get("chon", {})
        self.cb_cq["values"] = ["%s  [%s]" % (C.join_lines(c.get("TEN")), c.get("MA")) for c in self.s["cq"]]
        i = ch.get("cq", 0) if restore else self.cb_cq.current()
        if not (0 <= i < len(self.s["cq"])):
            i = 0
        if self.s["cq"]:
            self.cb_cq.current(i)
        self.cb_ht.current(ch.get("ht", 0) if 0 <= ch.get("ht", 0) < 8 else 0)
        self._on_cq(keep_loai=ch.get("loai", ""), keep_nk=ch.get("nk", -1))

    def _on_cq(self, keep_loai=None, keep_nk=None):
        cq = self.cur_cq()
        old = keep_loai if keep_loai is not None else (self.cur_loai() or {}).get("TEN", "")
        self.loais = C.loai_for(self.s, cq) if cq else []
        self.cb_loai["values"] = [x.get("TEN") for x in self.loais]
        idx = next((i for i, x in enumerate(self.loais) if x.get("TEN") == old), 0)
        if self.loais:
            self.cb_loai.current(idx)
        else:
            self.cb_loai.set("")
        self.nks = C.nk_for(self.s, cq) if cq else []
        self.cb_nk["values"] = ["%s - %s" % (x.get("HO_TEN"), C.join_lines(x.get("CHUC_VU"))) for x in self.nks]
        k = keep_nk if (keep_nk is not None and 0 <= keep_nk < len(self.nks)) else 0
        if self.nks:
            self.cb_nk.current(k)
        else:
            self.cb_nk.set("")
        khoi = (cq or {}).get("KHOI", "")
        std = {"DANG": "Hướng dẫn 05-HD/VPTW", "NN": "Nghị định 30/2020/NĐ-CP"}.get(khoi.upper(), "khối " + khoi)
        self.lbl_khoi.configure(text="Thể thức: " + std)
        self._on_sel()

    def _on_sel(self):
        self.s["chon"] = {"cq": self.cb_cq.current(), "loai": (self.cur_loai() or {}).get("TEN", ""),
                          "nk": self.cb_nk.current(), "ht": max(0, self.cb_ht.current())}
        try:
            C.save(self.s)
        except Exception:
            pass
        if hasattr(self, "kg"):
            lo = self.cur_loai() or {}
            self.kg_lbl.configure(text=(lo.get("KINH_GUI") or "Kính gửi") + ":")
            self.kg.enable(bool(lo.get("KINH_GUI")))

    def cur_cq(self):
        i = self.cb_cq.current()
        return self.s["cq"][i] if 0 <= i < len(self.s["cq"]) else None

    def cur_loai(self):
        i = self.cb_loai.current() if hasattr(self, "loais") else -1
        return self.loais[i] if 0 <= i < len(getattr(self, "loais", [])) else None

    def cur_nk(self):
        i = self.cb_nk.current() if hasattr(self, "nks") else -1
        return self.nks[i] if 0 <= i < len(getattr(self, "nks", [])) else None

    def ctx(self, need_nk=True):
        cq, lo, nk = self.cur_cq(), self.cur_loai(), self.cur_nk()
        if not cq:
            messagebox.showwarning(APP_TITLE, "Chưa chọn cơ quan ban hành.")
            return None
        if (cq.get("KHOI") or "").upper() not in self.s["profiles"]:
            messagebox.showwarning(APP_TITLE, "Khối “%s” của cơ quan chưa có trong Thông số thể thức (thẻ Thiết đặt)." % cq.get("KHOI"))
            return None
        if not lo:
            messagebox.showwarning(APP_TITLE, "Chưa chọn loại văn bản (hoặc chưa khai báo loại văn bản cho khối %s)." % cq.get("KHOI"))
            return None
        if need_nk and not nk:
            messagebox.showwarning(APP_TITLE, "Cơ quan này chưa khai báo người ký (thẻ Thiết đặt > Người ký).")
            return None
        return C.Ctx(self.s, cq, lo, nk or {}, max(0, self.cb_ht.current()))

    # ---------- the 1: soan moi ----------
    def _tab_new(self, nb):
        f = ttk.Frame(nb, padding=8)
        nb.add(f, text="  Soạn văn bản mới  ")
        today = datetime.date.today()
        r0 = ttk.Frame(f)
        r0.grid(row=0, column=0, columnspan=3, sticky="w")
        self.e_so, self.e_ngay, self.e_thang, self.e_nam = (ttk.Entry(r0, width=w) for w in (8, 5, 5, 7))
        for lb, e in (("Số:", self.e_so), ("Ngày:", self.e_ngay), ("Tháng:", self.e_thang), ("Năm:", self.e_nam)):
            ttk.Label(r0, text=lb).pack(side="left", padx=(8, 2))
            e.pack(side="left")
        self.e_nam.insert(0, str(today.year))
        ttk.Label(r0, text="   (để trống số, ngày nếu chưa cấp số)", foreground="#666").pack(side="left")
        ttk.Label(f, text="Trích yếu:").grid(row=1, column=0, sticky="nw", pady=4)
        self.ty = TextBox(f, height=2)
        self.ty.grid(row=1, column=1, sticky="we", pady=4)
        self.kg_lbl = ttk.Label(f, text="Kính gửi:")
        self.kg_lbl.grid(row=2, column=0, sticky="nw", pady=4)
        self.kg = TextBox(f, height=3)
        self.kg.grid(row=2, column=1, sticky="we", pady=4)
        ttk.Label(f, text="(mỗi nơi một dòng)", foreground="#666").grid(row=2, column=2, sticky="nw")
        ttk.Label(f, text="Nội dung:").grid(row=3, column=0, sticky="nw", pady=4)
        self.nd = TextBox(f, height=14)
        self.nd.grid(row=3, column=1, sticky="nsew", pady=4)
        side = ttk.Frame(f)
        side.grid(row=3, column=2, sticky="nw", padx=6)
        ttk.Button(side, text="Nạp khung mẫu", command=self._load_khung).pack(fill="x")
        ttk.Label(side, text="Mỗi dòng một đoạn.\nĐầu dòng:\n[D] đậm  [N] nghiêng\n[G] giữa đậm  [C] giữa\n"
                             "[S] sát lề trái\nTrong dòng:\n**đậm**  __nghiêng__\nDấu ... sẽ tô vàng.",
                  foreground="#444", justify="left").pack(fill="x", pady=8)
        ttk.Label(f, text="Nơi nhận:").grid(row=4, column=0, sticky="nw", pady=4)
        self.nn = TextBox(f, height=4)
        self.nn.grid(row=4, column=1, sticky="we", pady=4)
        ttk.Button(f, text="Mặc định", command=self._load_nn).grid(row=4, column=2, sticky="nw", padx=6)
        bf = ttk.Frame(f)
        bf.grid(row=5, column=1, sticky="e", pady=8)
        ttk.Button(bf, text="Tạo văn bản (.docx)…", command=self._make_new).pack(side="right")
        f.columnconfigure(1, weight=1)
        f.rowconfigure(3, weight=1)

    def _load_khung(self):
        c = self.ctx(False)
        if c:
            if self.nd.get().strip() and not messagebox.askyesno(APP_TITLE, "Thay nội dung đang có bằng khung mẫu?"):
                return
            self.nd.set(engine.tokens(c, c.loai.get("KHUNG", "")))

    def _load_nn(self):
        c = self.ctx(False)
        if c:
            self.nn.set("\n".join(engine.default_noi_nhan(c)))

    def _make_new(self):
        c = self.ctx(True)
        if not c:
            return
        info = {"so": self.e_so.get(), "ngay": self.e_ngay.get(), "thang": self.e_thang.get(), "nam": self.e_nam.get(),
                "trich_yeu": self.ty.lines(), "kinh_gui": self.kg.lines(), "noi_dung": self.nd.get().strip(),
                "noi_nhan": self.nn.lines()}
        try:
            doc = engine.build_new(c, info)
        except Exception as e:
            traceback.print_exc()
            messagebox.showerror(APP_TITLE, "Lỗi khi tạo văn bản: %s" % e)
            return
        name = "%s_%s.docx" % (c.loai.get("VIET_TAT", "VB"), datetime.date.today().strftime("%d%m%Y"))
        p = filedialog.asksaveasfilename(title="Lưu văn bản", defaultextension=".docx", initialfile=name,
                                         filetypes=[("Word", "*.docx")])
        if not p:
            return
        if save_doc(doc, p):
            msg = "Đã tạo: %s" % p
            if c.warnings:
                msg += "\n\nLưu ý:\n- " + "\n- ".join(c.warnings)
            if messagebox.askyesno(APP_TITLE, msg + "\n\nMở văn bản bằng Word?"):
                open_path(p)

    # ---------- the 2: dinh dang ----------
    def _tab_format(self, nb):
        f = ttk.Frame(nb, padding=8)
        nb.add(f, text="  Định dạng văn bản có sẵn  ")
        ttk.Label(f, text="Chọn một hoặc nhiều file .docx. Kết quả lưu thành file mới có đuôi _TT, không sửa file gốc.").pack(anchor="w")
        lf = ttk.Frame(f)
        lf.pack(fill="both", expand=True, pady=6)
        self.lst = tk.Listbox(lf, height=8, selectmode="extended")
        self.lst.pack(side="left", fill="both", expand=True)
        bf = ttk.Frame(lf)
        bf.pack(side="left", fill="y", padx=6)
        ttk.Button(bf, text="Thêm file…", command=self._add_files).pack(fill="x")
        ttk.Button(bf, text="Bỏ file chọn", command=lambda: [self.lst.delete(i) for i in reversed(self.lst.curselection())]).pack(fill="x", pady=4)
        ttk.Button(bf, text="Bỏ tất cả", command=lambda: self.lst.delete(0, "end")).pack(fill="x")
        of = ttk.LabelFrame(f, text="Làm gì", padding=6)
        of.pack(fill="x")
        self.o_trang = tk.BooleanVar(value=True)
        self.o_td = tk.BooleanVar(value=False)
        self.o_ck = tk.BooleanVar(value=False)
        self.o_pl = tk.BooleanVar(value=False)
        for txt, v in (("Định dạng trang và nội dung (khổ giấy, lề, số trang, phông, cỡ chữ, giãn dòng, lùi đầu dòng, chú thích)", self.o_trang),
                       ("Dựng lại tiêu đề theo cơ quan đang chọn (giữ số, ngày tháng)", self.o_td),
                       ("Dựng lại khối nơi nhận - chữ ký theo người ký đang chọn (giữ các dòng nơi nhận)", self.o_ck),
                       ("Thêm trang phụ lục ở cuối", self.o_pl)):
            ttk.Checkbutton(of, text=txt, variable=v).pack(anchor="w")
        ttk.Button(f, text="Định dạng", command=self._do_format).pack(anchor="e", pady=6)
        self.log = TextBox(f, height=10)
        self.log.pack(fill="both", expand=True)

    def _add_files(self):
        for p in filedialog.askopenfilenames(title="Chọn văn bản", filetypes=[("Word", "*.docx *.doc")]):
            if p not in self.lst.get(0, "end"):
                self.lst.insert("end", p)

    def _log(self, s):
        self.log.t.insert("end", s + "\n")
        self.log.t.see("end")
        self.update_idletasks()

    def _do_format(self):
        files = list(self.lst.get(0, "end"))
        if not files:
            return messagebox.showinfo(APP_TITLE, "Chưa chọn file.")
        c = self.ctx(self.o_ck.get())
        if not c:
            return
        last = None
        for p in files:
            self._log("— " + os.path.basename(p))
            try:
                c.warnings = []
                doc = load_docx(p)
                for m in engine.format_doc(doc, c, self.o_trang.get(), self.o_td.get(), self.o_ck.get()):
                    self._log("   " + m)
                if self.o_pl.get():
                    self._log("   Thêm " + engine.add_phu_luc(doc, c))
                q = out_name(p, "_TT")
                if save_doc(doc, q):
                    self._log("   ⇒ " + q)
                    last = q
            except Exception as e:
                traceback.print_exc()
                self._log("   LỖI: %s" % e)
        if last and messagebox.askyesno(APP_TITLE, "Xong. Mở file kết quả cuối cùng?"):
            open_path(last)

    # ---------- the 3: ra soat ----------
    def _tab_check(self, nb):
        f = ttk.Frame(nb, padding=8)
        nb.add(f, text="  Rà soát lỗi  ")
        r = ttk.Frame(f)
        r.pack(fill="x")
        ttk.Label(r, text="File:").pack(side="left")
        self.ck_file = ttk.Entry(r)
        self.ck_file.pack(side="left", fill="x", expand=True, padx=4)
        ttk.Button(r, text="Chọn…", command=self._pick_check).pack(side="left")
        mf = ttk.LabelFrame(f, text="Cách làm (kết quả lưu file mới có đuôi _RaSoat)", padding=6)
        mf.pack(fill="x", pady=6)
        self.ck_mode = tk.StringVar(value="sua_danh_dau")
        for txt, v in (("Chỉ đánh dấu: ghi nhận xét [TT] vào chỗ cần xem", "danh_dau"),
                       ("Sửa nhóm lỗi an toàn theo quy ước: chữ sai ĐỎ gạch ngang, chữ sửa XANH liền sau; lỗi khác ghi nhận xét", "sua_danh_dau"),
                       ("Sửa thẳng nhóm lỗi an toàn (không đánh dấu); lỗi khác ghi nhận xét", "sua_thang")):
            ttk.Radiobutton(mf, text=txt, value=v, variable=self.ck_mode).pack(anchor="w")
        ttk.Label(mf, text="Nhóm lỗi an toàn: ngoặc kép, dấu nháy, dấu thanh kiểu cũ (uỷ, hoà), dấu cách, số ký hiệu, viết hoa thường gặp.",
                  foreground="#555").pack(anchor="w")
        bf = ttk.Frame(f)
        bf.pack(fill="x")
        ttk.Button(bf, text="Rà soát", command=self._do_check).pack(side="right")
        self.btn_open_ck = ttk.Button(bf, text="Mở file kết quả", state="disabled",
                                      command=lambda: open_path(self.ck_out))
        self.btn_open_ck.pack(side="right", padx=6)
        self.ck_sum = ttk.Label(bf, text="")
        self.ck_sum.pack(side="left")
        cols = ("nhom", "sai", "sua", "ghichu", "doan")
        self.ck_tv = ttk.Treeview(f, columns=cols, show="headings")
        for c, t, w in zip(cols, ("Nhóm", "Chỗ sai", "Đề xuất", "Ghi chú", "Đoạn văn"), (110, 140, 140, 300, 420)):
            self.ck_tv.heading(c, text=t)
            self.ck_tv.column(c, width=w)
        self.ck_tv.pack(fill="both", expand=True, pady=6)

    def _pick_check(self):
        p = filedialog.askopenfilename(title="Chọn văn bản", filetypes=[("Word", "*.docx *.doc")])
        if p:
            self.ck_file.delete(0, "end")
            self.ck_file.insert(0, p)

    def _do_check(self):
        p = self.ck_file.get().strip()
        if not p or not os.path.exists(p):
            return messagebox.showinfo(APP_TITLE, "Chọn file cần rà soát.")
        c = self.ctx(False)
        if not c:
            return
        try:
            doc = load_docx(p)
            found, nfix = raloi.check(doc, c, self.ck_mode.get())
        except Exception as e:
            traceback.print_exc()
            return messagebox.showerror(APP_TITLE, "Lỗi khi rà soát: %s" % e)
        self.ck_tv.delete(*self.ck_tv.get_children())
        groups = {}
        for x in found:
            groups[x["nhom"]] = groups.get(x["nhom"], 0) + 1
            self.ck_tv.insert("", "end", values=(x["nhom"], x["sai"], x["sua"] if x["sua"] is not None else "",
                                                  x["ghi_chu"], x["doan"]))
        q = out_name(p, "_RaSoat")
        if save_doc(doc, q):
            self.ck_out = q
            self.btn_open_ck.configure(state="normal")
        summary = ", ".join("%s: %d" % kv for kv in groups.items()) or "không phát hiện lỗi"
        self.ck_sum.configure(text="%d chỗ (%s). Đã sửa %d." % (len(found), summary, nfix))

    # ---------- the 4: thiet dat ----------
    def _tab_settings(self, nb):
        f = ttk.Frame(nb, padding=8)
        nb.add(f, text="  Thiết đặt  ")
        top = ttk.Frame(f)
        top.pack(fill="x")
        ttk.Button(top, text="Lưu thiết đặt", command=self._save_settings).pack(side="left")
        ttk.Button(top, text="Nhập từ ThietDat.docx (add-in)…", command=self._import_docx).pack(side="left", padx=4)
        ttk.Button(top, text="Xuất cấu hình…", command=self._export_json).pack(side="left")
        ttk.Button(top, text="Nhập cấu hình…", command=self._import_json).pack(side="left", padx=4)
        ttk.Button(top, text="Khôi phục mặc định", command=self._reset).pack(side="left")
        ttk.Button(top, text="Mở thư mục cấu hình", command=lambda: open_path(C.app_dir())).pack(side="left", padx=4)
        self.st_lbl = ttk.Label(top, text="")
        self.st_lbl.pack(side="right")
        self.snb = ttk.Notebook(f)
        self.snb.pack(fill="both", expand=True, pady=6)
        self._build_editors()

    def _build_editors(self):
        for t in self.snb.tabs():
            self.snb.forget(t)
        ch = self._mark_dirty
        self.ed_cq = RowEditor(self.snb, self.s["cq"], C.CQ_KEYS, C.CQ_LABELS, ("DONG_TREN", "TEN"),
                               ["MA", "KHOI", "TEN", "KY_HIEU", "TAP_THE"], ch)
        self.ed_nk = RowEditor(self.snb, self.s["nk"], C.NK_KEYS, C.NK_LABELS, ("CHUC_VU",),
                               ["MA_CQ", "HO_TEN", "CHUC_VU", "HT_MAC_DINH"], ch)
        self.ed_loai = RowEditor(self.snb, self.s["loai"], C.LOAI_KEYS, C.LOAI_LABELS, ("KHUNG",),
                                 ["KHOI", "TEN", "VIET_TAT", "KINH_GUI", "HIEN_TEN_LOAI"], ch)
        self.ed_prof = ProfileEditor(self.snb, self.s, ch)
        self.snb.add(self.ed_cq, text="Cơ quan")
        self.snb.add(self.ed_nk, text="Người ký")
        self.snb.add(self.ed_loai, text="Loại văn bản")
        self.snb.add(self.ed_prof, text="Thông số thể thức")

    def _mark_dirty(self):
        self.dirty = True
        self.st_lbl.configure(text="Có thay đổi chưa lưu", foreground="#C00000")

    def _save_settings(self):
        try:
            C.save(self.s)
        except Exception as e:
            return messagebox.showerror(APP_TITLE, "Không lưu được: %s" % e)
        self.dirty = False
        self.st_lbl.configure(text="Đã lưu " + datetime.datetime.now().strftime("%H:%M:%S"), foreground="#1F4E79")
        self._fill_combos()

    def _replace_settings(self, s):
        self.s.clear()
        self.s.update(s)
        self._build_editors()
        self._save_settings()

    def _import_docx(self):
        p = filedialog.askopenfilename(title="Chọn ThietDat.docx", filetypes=[("Word", "*.docx")])
        if not p:
            return
        try:
            s = C.import_thietdat(p)
        except Exception as e:
            return messagebox.showerror(APP_TITLE, "Không đọc được: %s" % e)
        if messagebox.askyesno(APP_TITLE, "Thay toàn bộ thiết đặt bằng dữ liệu trong file?\n(%d cơ quan, %d người ký, %d loại văn bản)"
                               % (len(s["cq"]), len(s["nk"]), len(s["loai"]))):
            self._replace_settings(s)

    def _export_json(self):
        p = filedialog.asksaveasfilename(title="Xuất cấu hình", defaultextension=".json", initialfile="TheThucVB_cauhinh.json",
                                         filetypes=[("Cấu hình", "*.json")])
        if p:
            C.save(self.s, p)
            messagebox.showinfo(APP_TITLE, "Đã xuất: %s\nGửi file này cho máy khác, bấm “Nhập cấu hình” để dùng chung." % p)

    def _import_json(self):
        p = filedialog.askopenfilename(title="Nhập cấu hình", filetypes=[("Cấu hình", "*.json")])
        if not p:
            return
        try:
            s = C.load(p)
        except Exception as e:
            return messagebox.showerror(APP_TITLE, "File không hợp lệ: %s" % e)
        if messagebox.askyesno(APP_TITLE, "Thay toàn bộ thiết đặt bằng file này?"):
            self._replace_settings(s)

    def _reset(self):
        if messagebox.askyesno(APP_TITLE, "Khôi phục thiết đặt mặc định? Mọi thay đổi sẽ mất."):
            self._replace_settings(C.default_settings())

    # ---------- the 5: huong dan ----------
    def _tab_help(self, nb):
        f = ttk.Frame(nb, padding=12)
        nb.add(f, text="  Hướng dẫn  ")
        t = TextBox(f, height=20)
        t.pack(fill="both", expand=True)
        t.set(HELP_TEXT % {"cfg": C.config_path(), "ver": VERSION})
        t.enable(False)

    def _close(self):
        if self.dirty and messagebox.askyesno(APP_TITLE, "Thiết đặt có thay đổi chưa lưu. Lưu trước khi thoát?"):
            self._save_settings()
        self.destroy()


HELP_TEXT = """PHẦN MỀM THỂ THỨC VĂN BẢN %(ver)s

Phần mềm chạy độc lập, không cần add-in hay macro; làm việc trực tiếp trên file .docx. Văn bản Đảng theo Hướng dẫn số 05-HD/VPTW; văn bản chính quyền, đơn vị sự nghiệp, thôn theo Nghị định số 30/2020/NĐ-CP. Thể thức tự chọn theo cột Khối của cơ quan.

1. Chọn ở trên cùng: Cơ quan ban hành, Loại văn bản, Người ký, Hình thức ký.
   - Hình thức “Tự động”: người đứng đầu ký trực tiếp hoặc thay mặt tập thể (T/M, TM.); cấp phó ký thay (K/T, KT.). Chọn cụ thể khi cần thừa lệnh, thừa ủy quyền, quyền.

2. Soạn văn bản mới: điền số, ngày, trích yếu, kính gửi, nội dung, nơi nhận → “Tạo văn bản”. Chỗ còn “...” được tô vàng để điền tiếp trong Word.

3. Định dạng văn bản có sẵn: chọn file, tích việc cần làm → “Định dạng”. File gốc giữ nguyên; kết quả là file mới đuôi _TT.

4. Rà soát lỗi: chọn file và cách làm → “Rà soát”. Kết quả là file mới đuôi _RaSoat: lỗi được ghi nhận xét [TT] hoặc sửa theo quy ước (chữ sai đỏ gạch ngang, chữ sửa xanh). Danh sách lỗi hiện ngay trong phần mềm.

5. Thiết đặt: sửa cơ quan, người ký, loại văn bản, thông số thể thức → “Lưu thiết đặt”.
   - Thêm thôn, chi bộ, trường học: thẻ Cơ quan, chọn dòng mẫu (THON-MAU, CB-MAU, TRUONG-MAU) → “Nhân bản” → sửa Mã, Tên, Ký hiệu → “Ghi dòng này”; thẻ Người ký thêm người ký với đúng Mã cơ quan.
   - Dùng chung cho cả xã: “Xuất cấu hình” rồi gửi file .json cho máy khác “Nhập cấu hình”.
   - Đã dùng add-in: “Nhập từ ThietDat.docx” để lấy lại dữ liệu đã khai.

File cấu hình: %(cfg)s

Lưu ý: phần mềm chỉ lo thể thức; nội dung, số liệu, căn cứ, thẩm quyền do người soạn chịu trách nhiệm. Thông số mặc định cần đối chiếu với HD 05-HD/VPTW, NĐ 30/2020/NĐ-CP và văn bản sửa đổi, thay thế (nếu có). Văn bản mật: xử lý theo quy định bảo vệ bí mật nhà nước; phần mềm không gửi dữ liệu ra ngoài máy.
"""


def main():
    app = App()
    app.mainloop()
