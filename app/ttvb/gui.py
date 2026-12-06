"""Giao dien hien dai (CustomTkinter) - phan mem The thuc van ban."""
import datetime
import queue
import os
import subprocess
import sys
import threading
import traceback
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

import customtkinter as ctk

from . import config as C
from . import engine, raloi

APP_TITLE = "Thể thức văn bản"
VERSION = "2.0.1"

RED = "#C00000"
RED_H = "#A00000"
NAVY = "#1F4E79"
NAVY_H = "#173B5C"
SIDE = "#14213D"
SIDE_H = "#22335A"
GOLD = "#FFC000"
BG = ("#F3F5F9", "#1B1E24")
CARD = ("#FFFFFF", "#262A33")
MUTED = ("#5B6472", "#A3ABB8")
UI = "Segoe UI" if sys.platform.startswith("win") else "DejaVu Sans"


def F(size=13, weight="normal"):
    return ctk.CTkFont(family=UI, size=size, weight=weight)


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
    base, _ext = os.path.splitext(path)
    p = base + suffix + ".docx"
    k = 2
    while os.path.exists(p):
        p = "%s%s_%d.docx" % (base, suffix, k)
        k += 1
    return p


def load_docx(path):
    from docx import Document
    if path.lower().endswith(".doc"):
        raise ValueError("chỉ đọc được file .docx (mở file .doc bằng Word, Save As > Word Document .docx)")
    return Document(path)


# ======================= Thanh phan dung chung =======================
class Card(ctk.CTkFrame):
    def __init__(self, master, title=None, subtitle=None, **kw):
        super().__init__(master, fg_color=CARD, corner_radius=14, **kw)
        self.body = self
        if title:
            ctk.CTkLabel(self, text=title, font=F(15, "bold"), anchor="w").pack(fill="x", padx=18, pady=(14, 0))
        if subtitle:
            ctk.CTkLabel(self, text=subtitle, font=F(12), text_color=MUTED, anchor="w", justify="left",
                         wraplength=520).pack(fill="x", padx=18, pady=(2, 0))


class TextArea(ctk.CTkTextbox):
    def __init__(self, master, height=80, **kw):
        super().__init__(master, height=height, wrap="word", corner_radius=8, border_width=1,
                         font=ctk.CTkFont(family="Times New Roman", size=15), **kw)

    def val(self):
        return self.get("1.0", "end-1c")

    def set(self, v):
        self.delete("1.0", "end")
        self.insert("1.0", v or "")

    def lines(self):
        return [x for x in self.val().split("\n") if x.strip()]


def style_tree(root, dark=False):
    st = ttk.Style(root)
    try:
        st.theme_use("clam")
    except tk.TclError:
        pass
    bg, fg, head, sel = ("#262A33", "#E6E9EF", "#323745", NAVY) if dark else ("#FFFFFF", "#1F2937", "#EEF2F7", "#D6E4F5")
    st.configure("TT.Treeview", background=bg, fieldbackground=bg, foreground=fg, rowheight=28,
                 font=(UI, 10), borderwidth=0)
    st.configure("TT.Treeview.Heading", background=head, foreground=fg, font=(UI, 10, "bold"),
                 relief="flat", padding=(6, 6))
    st.map("TT.Treeview", background=[("selected", sel)], foreground=[("selected", "#FFFFFF" if dark else "#0B2545")])
    st.map("TT.Treeview.Heading", background=[("active", head)])


def tree(master, cols, heads, widths):
    fr = ctk.CTkFrame(master, fg_color="transparent")
    tv = ttk.Treeview(fr, columns=cols, show="headings", style="TT.Treeview", selectmode="browse")
    for c, h, w in zip(cols, heads, widths):
        tv.heading(c, text=h, anchor="w")
        tv.column(c, width=w, anchor="w", stretch=True)
    sb = ctk.CTkScrollbar(fr, command=tv.yview)
    tv.configure(yscrollcommand=sb.set)
    tv.pack(side="left", fill="both", expand=True)
    sb.pack(side="right", fill="y")
    return fr, tv


# ======================= Trang: Soan moi =======================
class PageNew(ctk.CTkScrollableFrame):
    def __init__(self, app):
        super().__init__(app.main, fg_color="transparent")
        self.app = app
        c = Card(self, "Thông tin văn bản", "Để trống số, ngày nếu chưa cấp số. Chỗ còn “...” sẽ được tô vàng để điền tiếp.")
        c.pack(fill="x", pady=(0, 12))
        g = ctk.CTkFrame(c, fg_color="transparent")
        g.pack(fill="x", padx=18, pady=12)
        self.e = {}
        for i, (k, lb, w) in enumerate((("so", "Số", 90), ("ngay", "Ngày", 60), ("thang", "Tháng", 60), ("nam", "Năm", 80))):
            ctk.CTkLabel(g, text=lb, font=F(13)).grid(row=0, column=i * 2, padx=(0 if i == 0 else 16, 6))
            e = ctk.CTkEntry(g, width=w, font=F(13))
            e.grid(row=0, column=i * 2 + 1)
            self.e[k] = e
        self.e["nam"].insert(0, str(datetime.date.today().year))
        f2 = ctk.CTkFrame(c, fg_color="transparent")
        f2.pack(fill="x", padx=18, pady=(0, 16))
        f2.columnconfigure(1, weight=1)
        ctk.CTkLabel(f2, text="Trích yếu", font=F(13)).grid(row=0, column=0, sticky="nw", padx=(0, 12), pady=4)
        self.ty = TextArea(f2, height=54)
        self.ty.grid(row=0, column=1, sticky="we", pady=4)
        self.kg_lbl = ctk.CTkLabel(f2, text="Kính gửi", font=F(13))
        self.kg_lbl.grid(row=1, column=0, sticky="nw", padx=(0, 12), pady=4)
        self.kg = TextArea(f2, height=70)
        self.kg.grid(row=1, column=1, sticky="we", pady=4)
        ctk.CTkLabel(f2, text="mỗi nơi nhận một dòng", font=F(11), text_color=MUTED).grid(row=2, column=1, sticky="w")

        c2 = Card(self, "Nội dung", "Mỗi dòng một đoạn. Đầu dòng: [D] đậm, [N] nghiêng, [G] giữa đậm, [C] giữa, [S] sát lề. "
                                    "Trong dòng: **đậm**, __nghiêng__.")
        c2.pack(fill="x", pady=(0, 12))
        bar = ctk.CTkFrame(c2, fg_color="transparent")
        bar.pack(fill="x", padx=18, pady=(10, 0))
        ctk.CTkButton(bar, text="Nạp khung mẫu", width=140, fg_color=NAVY, hover_color=NAVY_H, font=F(13),
                      command=self.load_khung).pack(side="left")
        self.nd = TextArea(c2, height=260)
        self.nd.pack(fill="x", padx=18, pady=(8, 16))

        c3 = Card(self, "Nơi nhận")
        c3.pack(fill="x", pady=(0, 12))
        f3 = ctk.CTkFrame(c3, fg_color="transparent")
        f3.pack(fill="x", padx=18, pady=(8, 16))
        self.nn = TextArea(f3, height=90)
        self.nn.pack(side="left", fill="x", expand=True)
        ctk.CTkButton(f3, text="Mặc định", width=110, fg_color="transparent", border_width=1, text_color=(NAVY, "#9CC3EA"),
                      border_color=NAVY, hover_color=("#E8EEF6", "#2E3646"), font=F(13),
                      command=self.load_nn).pack(side="left", padx=(12, 0), anchor="n")

        ctk.CTkButton(self, text="Tạo văn bản  →", height=44, width=220, font=F(15, "bold"), fg_color=RED,
                      hover_color=RED_H, corner_radius=10, command=self.make).pack(anchor="e", pady=(4, 20))

    def on_ctx(self):
        lo = self.app.cur_loai() or {}
        kg = lo.get("KINH_GUI") or ""
        self.kg_lbl.configure(text=kg or "Kính gửi")
        self.kg.configure(state="normal" if kg else "disabled")

    def load_khung(self):
        c = self.app.ctx(False)
        if c:
            if self.nd.val().strip() and not messagebox.askyesno(APP_TITLE, "Thay nội dung đang có bằng khung mẫu?"):
                return
            self.nd.set(engine.tokens(c, c.loai.get("KHUNG", "")))

    def load_nn(self):
        c = self.app.ctx(False)
        if c:
            self.nn.set("\n".join(engine.default_noi_nhan(c)))

    def make(self):
        c = self.app.ctx(True)
        if not c:
            return
        info = {k: e.get() for k, e in self.e.items()}
        info.update(trich_yeu=self.ty.lines(), kinh_gui=self.kg.lines() if c.loai.get("KINH_GUI") else [],
                    noi_dung=self.nd.val().strip(), noi_nhan=self.nn.lines())
        try:
            doc = engine.build_new(c, info)
        except Exception as e:
            traceback.print_exc()
            return messagebox.showerror(APP_TITLE, "Lỗi khi tạo văn bản: %s" % e)
        name = "%s_%s.docx" % (c.loai.get("VIET_TAT", "VB"), datetime.date.today().strftime("%d%m%Y"))
        p = filedialog.asksaveasfilename(title="Lưu văn bản", defaultextension=".docx", initialfile=name,
                                         filetypes=[("Word", "*.docx")])
        if not p:
            return
        try:
            doc.save(p)
        except PermissionError:
            return messagebox.showerror(APP_TITLE, "Không ghi được file (đang mở trong Word?):\n" + p)
        msg = "Đã tạo văn bản:\n" + p
        if c.warnings:
            msg += "\n\nLưu ý:\n- " + "\n- ".join(c.warnings)
        self.app.toast("Đã tạo " + os.path.basename(p))
        if messagebox.askyesno(APP_TITLE, msg + "\n\nMở bằng Word?"):
            open_path(p)


# ======================= Trang: Xu ly (dinh dang + sua loi) =======================
class PageProcess(ctk.CTkFrame):
    def __init__(self, app):
        super().__init__(app.main, fg_color="transparent")
        self.app = app
        self.files = []
        self.outputs = []
        opt = app.s.setdefault("tuy_chon", {})
        self.columnconfigure(0, weight=1, uniform="c")
        self.columnconfigure(1, weight=1, uniform="c")
        self.rowconfigure(1, weight=1)

        # --- danh sach file
        fc = Card(self, "Văn bản cần xử lý", "Chọn một hoặc nhiều file .docx. File gốc giữ nguyên; kết quả lưu file mới đuôi _TT cùng thư mục.")
        fc.grid(row=0, column=0, sticky="nsew", padx=(0, 12), pady=(0, 12))
        bar = ctk.CTkFrame(fc, fg_color="transparent")
        bar.pack(fill="x", padx=18, pady=(10, 6))
        ctk.CTkButton(bar, text="＋  Thêm file", width=130, fg_color=NAVY, hover_color=NAVY_H, font=F(13),
                      command=self.add_files).pack(side="left")
        ctk.CTkButton(bar, text="Xóa hết", width=90, fg_color="transparent", border_width=1, border_color=("#C9CFD8", "#4A5060"),
                      text_color=("#374151", "#D1D5DB"), hover_color=("#EEF1F5", "#2E3646"), font=F(13),
                      command=self.clear_files).pack(side="left", padx=8)
        self.count_lbl = ctk.CTkLabel(bar, text="", font=F(12), text_color=MUTED)
        self.count_lbl.pack(side="right")
        self.flist = ctk.CTkScrollableFrame(fc, height=150, fg_color=("#F7F9FC", "#20242C"), corner_radius=10)
        self.flist.pack(fill="both", expand=True, padx=18, pady=(0, 16))
        self.empty = ctk.CTkLabel(self.flist, text="Chưa có file. Bấm “＋ Thêm file”.", font=F(12), text_color=MUTED)
        self.empty.pack(pady=30)

        # --- tuy chon
        oc = Card(self, "Tùy chọn xử lý")
        oc.grid(row=0, column=1, rowspan=1, sticky="nsew", pady=(0, 12))
        osf = ctk.CTkScrollableFrame(oc, fg_color="transparent", height=230)
        osf.pack(fill="both", expand=True, padx=8, pady=(4, 8))
        self.v = {}

        def sec(text, color):
            fr = ctk.CTkFrame(osf, fg_color="transparent")
            fr.pack(fill="x", padx=8, pady=(10, 2))
            ctk.CTkFrame(fr, width=4, height=18, fg_color=color, corner_radius=2).pack(side="left")
            ctk.CTkLabel(fr, text=text, font=F(13, "bold")).pack(side="left", padx=8)

        def chk(key, text, default):
            var = tk.BooleanVar(value=opt.get(key, default))
            self.v[key] = var
            ctk.CTkCheckBox(osf, text=text, variable=var, font=F(12), checkbox_width=20, checkbox_height=20,
                            corner_radius=5, fg_color=NAVY, hover_color=NAVY_H,
                            command=self.save_opts).pack(anchor="w", padx=22, pady=3)

        sec("Định dạng", NAVY)
        chk("dd_trang", "Trang, nội dung (A4, lề, số trang, phông, giãn dòng)", True)
        chk("dd_tieude", "Dựng lại tiêu đề (giữ số, ngày tháng)", False)
        chk("dd_chuky", "Dựng lại nơi nhận - chữ ký theo người ký", False)
        chk("dd_phuluc", "Thêm trang phụ lục ở cuối", False)
        sec("Tự sửa lỗi", RED)
        for k, t in raloi.FIX_GROUPS:
            chk("sua_" + k, t, True)
        mf = ctk.CTkFrame(osf, fg_color="transparent")
        mf.pack(fill="x", padx=22, pady=(4, 2))
        ctk.CTkLabel(mf, text="Cách sửa:", font=F(12)).pack(side="left")
        self.mode = ctk.CTkSegmentedButton(mf, values=["Đánh dấu đỏ - xanh", "Sửa thẳng"], font=F(12),
                                           selected_color=RED, selected_hover_color=RED_H,
                                           command=lambda _v: self.save_opts())
        self.mode.set(opt.get("cach_sua", "Đánh dấu đỏ - xanh"))
        self.mode.pack(side="left", padx=8)
        ctk.CTkLabel(osf, text="Đánh dấu: chữ sai giữ nguyên, màu đỏ gạch ngang; chữ sửa màu xanh liền sau.",
                     font=F(11), text_color=MUTED, wraplength=380, justify="left").pack(anchor="w", padx=22)
        sec("Kiểm tra, ghi nhận xét [TT]", GOLD)
        for k, t in raloi.CHECK_GROUPS:
            chk("kt_" + k, t, True)

        # --- nut chay + ket qua
        rc = Card(self)
        rc.grid(row=1, column=0, columnspan=2, sticky="nsew")
        top = ctk.CTkFrame(rc, fg_color="transparent")
        top.pack(fill="x", padx=18, pady=(14, 8))
        self.run_btn = ctk.CTkButton(top, text="▶  Xử lý văn bản", height=42, width=200, font=F(15, "bold"),
                                     fg_color=RED, hover_color=RED_H, corner_radius=10, command=self.run)
        self.run_btn.pack(side="left")
        self.prog = ctk.CTkProgressBar(top, height=10, progress_color=NAVY)
        self.prog.set(0)
        self.prog.pack(side="left", fill="x", expand=True, padx=16)
        self.open_btn = ctk.CTkButton(top, text="Mở file kết quả", width=140, state="disabled", fg_color=NAVY,
                                      hover_color=NAVY_H, font=F(13), command=self.open_last)
        self.open_btn.pack(side="left")
        ctk.CTkButton(top, text="Mở thư mục", width=110, fg_color="transparent", border_width=1, border_color=NAVY,
                      text_color=(NAVY, "#9CC3EA"), hover_color=("#E8EEF6", "#2E3646"), font=F(13),
                      command=self.open_dir).pack(side="left", padx=(8, 0))
        self.sum_lbl = ctk.CTkLabel(rc, text="Kết quả sẽ hiện ở đây.", font=F(12), text_color=MUTED, anchor="w",
                                    justify="left", wraplength=1000)
        self.sum_lbl.pack(fill="x", padx=18)
        fr, self.tv = tree(rc, ("file", "nhom", "sai", "sua", "tt", "gc"),
                           ("Văn bản", "Nhóm", "Chỗ sai", "Sửa thành", "Trạng thái", "Ghi chú / việc đã làm"),
                           (150, 100, 140, 130, 90, 420))
        fr.pack(fill="both", expand=True, padx=18, pady=(6, 16))
        self.tag_colors(False)

    def tag_colors(self, dark):
        for t, (lc, dc) in {"fix": ("#1A7F37", "#4ADE80"), "note": ("#9A6700", "#FBBF24"),
                            "info": (NAVY, "#93C5FD"), "err": (RED, "#F87171")}.items():
            self.tv.tag_configure(t, foreground=dc if dark else lc)

    # --- file
    def add_files(self):
        for p in filedialog.askopenfilenames(title="Chọn văn bản", filetypes=[("Word", "*.docx *.doc")]):
            if p not in self.files:
                self.files.append(p)
        self.draw_files()

    def clear_files(self):
        self.files.clear()
        self.draw_files()

    def remove(self, p):
        self.files.remove(p)
        self.draw_files()

    def draw_files(self):
        for w in self.flist.winfo_children():
            w.destroy()
        if not self.files:
            self.empty = ctk.CTkLabel(self.flist, text="Chưa có file. Bấm “＋ Thêm file”.", font=F(12), text_color=MUTED)
            self.empty.pack(pady=30)
        for p in self.files:
            row = ctk.CTkFrame(self.flist, fg_color=CARD, corner_radius=8)
            row.pack(fill="x", pady=3, padx=2)
            ctk.CTkLabel(row, text="📄", font=F(14)).pack(side="left", padx=(10, 4))
            ctk.CTkLabel(row, text=os.path.basename(p), font=F(13), anchor="w").pack(side="left")
            ctk.CTkLabel(row, text=os.path.dirname(p), font=F(11), text_color=MUTED, anchor="w").pack(side="left", padx=10, fill="x", expand=True)
            ctk.CTkButton(row, text="✕", width=28, height=24, fg_color="transparent", text_color=MUTED,
                          hover_color=("#FDE2E2", "#4A2A2A"), command=lambda q=p: self.remove(q)).pack(side="right", padx=6, pady=4)
        self.count_lbl.configure(text="%d file" % len(self.files) if self.files else "")

    # --- tuy chon
    def save_opts(self):
        opt = {k: v.get() for k, v in self.v.items()}
        opt["cach_sua"] = self.mode.get()
        self.app.s["tuy_chon"] = opt
        self.app.persist()

    def on_ctx(self):
        pass

    # --- chay
    def run(self):
        if not self.files:
            return messagebox.showinfo(APP_TITLE, "Chưa chọn văn bản. Bấm “＋ Thêm file”.")
        o = {k: v.get() for k, v in self.v.items()}
        c = self.app.ctx(o["dd_chuky"])
        if not c:
            return
        fix = {k for k, _ in raloi.FIX_GROUPS if o.get("sua_" + k)}
        kiem = {k for k, _ in raloi.CHECK_GROUPS if o.get("kt_" + k)}
        mode = "sua_thang" if self.mode.get() == "Sửa thẳng" else "sua_danh_dau"
        if not (o["dd_trang"] or o["dd_tieude"] or o["dd_chuky"] or o["dd_phuluc"] or fix or kiem):
            return messagebox.showinfo(APP_TITLE, "Chưa tích việc nào trong Tùy chọn xử lý.")
        self.tv.delete(*self.tv.get_children())
        self.run_btn.configure(state="disabled", text="Đang xử lý…")
        self.prog.set(0)
        self.outputs = []
        files = list(self.files)
        self.q = queue.Queue()
        threading.Thread(target=self._work, args=(files, c, o, fix, kiem, mode), daemon=True).start()
        self.after(100, self._poll)

    def _poll(self):
        try:
            while True:
                item = self.q.get_nowait()
                if item[0] == "show":
                    self._show(*item[1:])
                else:
                    self._done(*item[1:])
                    return
        except queue.Empty:
            pass
        self.after(100, self._poll)

    def _work(self, files, c, o, fix, kiem, mode):
        tot = {"sua": 0, "nx": 0, "loi": 0}
        for i, p in enumerate(files):
            name = os.path.basename(p)
            rows = []
            try:
                c.warnings = []
                doc = load_docx(p)
                if o["dd_trang"] or o["dd_tieude"] or o["dd_chuky"]:
                    for m in engine.format_doc(doc, c, o["dd_trang"], o["dd_tieude"], o["dd_chuky"]):
                        rows.append(("Định dạng", "", "", "Đã làm", m, "info"))
                if o["dd_phuluc"]:
                    rows.append(("Định dạng", "", "", "Đã làm", "Thêm " + engine.add_phu_luc(doc, c), "info"))
                if fix or kiem:
                    found, nfix = raloi.check(doc, c, mode, fix, kiem)
                    for x in found:
                        if x.get("da_sua"):
                            tot["sua"] += 1
                            rows.append((x["nhom"], x["sai"], x["sua"] or "", "Đã sửa", x["ghi_chu"], "fix"))
                        else:
                            tot["nx"] += 1
                            rows.append((x["nhom"], x["sai"], x["sua"] or "", "Nhận xét", x["ghi_chu"] +
                                         ("  —  " + x["doan"] if x["doan"] else ""), "note"))
                q = out_name(p, "_TT")
                doc.save(q)
                self.outputs.append(q)
                rows.append(("Lưu file", "", "", "Xong", q, "info"))
            except PermissionError:
                tot["loi"] += 1
                rows.append(("Lỗi", "", "", "Lỗi", "Không ghi được file kết quả (đang mở trong Word?)", "err"))
            except Exception as e:
                traceback.print_exc()
                tot["loi"] += 1
                rows.append(("Lỗi", "", "", "Lỗi", str(e), "err"))
            self.q.put(("show", name, rows, (i + 1) / len(files)))
        self.q.put(("done", tot, len(files)))

    def _show(self, name, rows, frac):
        for nh, sai, sua, tt, gc, tag in rows:
            self.tv.insert("", "end", values=(name, nh, sai, sua, tt, gc), tags=(tag,))
        self.prog.set(frac)

    def _done(self, tot, n):
        self.run_btn.configure(state="normal", text="▶  Xử lý văn bản")
        self.open_btn.configure(state="normal" if self.outputs else "disabled")
        self.sum_lbl.configure(text="Đã xử lý %d văn bản: tự sửa %d chỗ, ghi %d nhận xét [TT]%s. Mở file kết quả trong Word "
                                    "để xem nhận xét ở lề phải." % (n, tot["sua"], tot["nx"],
                                                                   ", %d lỗi" % tot["loi"] if tot["loi"] else ""),
                               text_color=(NAVY, "#9CC3EA"))
        self.app.toast("Xong %d văn bản" % n)

    def open_last(self):
        if self.outputs:
            open_path(self.outputs[-1])

    def open_dir(self):
        p = self.outputs[-1] if self.outputs else (self.files[0] if self.files else None)
        if p:
            open_path(os.path.dirname(p))


# ======================= Trang: Thiet dat =======================
class RowEditor(ctk.CTkFrame):
    def __init__(self, master, app, rows, keys, labels, multiline=(), show=None):
        super().__init__(master, fg_color="transparent")
        self.app, self.rows, self.keys, self.labels = app, rows, keys, labels
        self.multiline = set(multiline)
        self.show = show or keys[:4]
        self.cur = None
        self.columnconfigure(0, weight=3)
        self.columnconfigure(1, weight=2)
        self.rowconfigure(0, weight=1)
        fr, self.tv = tree(self, self.show, [labels[keys.index(k)] for k in self.show], [130] * len(self.show))
        fr.grid(row=0, column=0, sticky="nsew", padx=(0, 12))
        self.tv.bind("<<TreeviewSelect>>", self._select)
        right = ctk.CTkScrollableFrame(self, fg_color=("#F7F9FC", "#20242C"), corner_radius=10)
        right.grid(row=0, column=1, sticky="nsew")
        self.w = {}
        for k, lb in zip(keys, labels):
            ctk.CTkLabel(right, text=lb, font=F(12), text_color=MUTED, anchor="w", wraplength=320,
                         justify="left").pack(fill="x", padx=10, pady=(8, 0))
            if k in self.multiline:
                e = TextArea(right, height=140 if k == "KHUNG" else 52)
            else:
                e = ctk.CTkEntry(right, font=F(13))
            e.pack(fill="x", padx=10)
            self.w[k] = e
        bf = ctk.CTkFrame(right, fg_color="transparent")
        bf.pack(fill="x", padx=10, pady=12)
        ctk.CTkButton(bf, text="Ghi", width=70, fg_color=RED, hover_color=RED_H, command=self._apply).pack(side="left")
        for t, cmd in (("Thêm mới", self._add), ("Nhân bản", self._dup), ("Xóa", self._del),
                       ("▲", lambda: self._move(-1)), ("▼", lambda: self._move(1))):
            ctk.CTkButton(bf, text=t, width=36 if len(t) == 1 else 76, fg_color=NAVY, hover_color=NAVY_H,
                          command=cmd).pack(side="left", padx=(6, 0))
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
            if isinstance(e, TextArea):
                e.set(r.get(k, ""))
            else:
                e.delete(0, "end")
                e.insert(0, r.get(k, ""))

    def _read(self):
        return {k: (e.val().strip("\n") if isinstance(e, TextArea) else e.get().strip()) for k, e in self.w.items()}

    def _apply(self):
        if self.cur is None:
            return self._add()
        self.rows[self.cur].update(self._read())
        self.refresh(self.cur)
        self.app.settings_changed()

    def _add(self):
        self.rows.append(self._read())
        self.refresh(len(self.rows) - 1)
        self._select()
        self.app.settings_changed()

    def _dup(self):
        if self.cur is None:
            return
        self.rows.insert(self.cur + 1, dict(self.rows[self.cur]))
        self.refresh(self.cur + 1)
        self._select()
        self.app.settings_changed()

    def _del(self):
        if self.cur is None or not messagebox.askyesno(APP_TITLE, "Xóa dòng đang chọn?"):
            return
        del self.rows[self.cur]
        self.cur = None
        self.refresh()
        self.app.settings_changed()

    def _move(self, d):
        i = self.cur
        if i is None or not (0 <= i + d < len(self.rows)):
            return
        self.rows[i], self.rows[i + d] = self.rows[i + d], self.rows[i]
        self.cur = i + d
        self.refresh(self.cur)
        self.app.settings_changed()


class ProfileEditor(ctk.CTkFrame):
    def __init__(self, master, app):
        super().__init__(master, fg_color="transparent")
        self.app, self.s = app, app.s
        self.key = None
        self.columnconfigure(0, weight=3)
        self.columnconfigure(1, weight=1)
        self.rowconfigure(0, weight=1)
        self.build()

    def codes(self):
        return list(self.s["profiles"].keys())

    def build(self):
        for w in self.winfo_children():
            w.destroy()
        cols = ["MA", "YN"] + self.codes()
        fr, self.tv = tree(self, cols, ["Mã thông số", "Ý nghĩa"] + self.codes(), [150, 330] + [140] * len(self.codes()))
        fr.grid(row=0, column=0, sticky="nsew", padx=(0, 12))
        for k in C.PROFILE_ORDER:
            self.tv.insert("", "end", iid=k, values=[k, C.PROFILE_DESC.get(k, "")] +
                           [self.s["profiles"][c].get(k, "") for c in self.codes()])
        self.tv.bind("<<TreeviewSelect>>", self._select)
        right = ctk.CTkFrame(self, fg_color=("#F7F9FC", "#20242C"), corner_radius=10)
        right.grid(row=0, column=1, sticky="nsew")
        self.lbl = ctk.CTkLabel(right, text="Chọn một thông số", font=F(14, "bold"), anchor="w")
        self.lbl.pack(fill="x", padx=12, pady=(12, 0))
        self.desc = ctk.CTkLabel(right, text="", font=F(12), text_color=MUTED, wraplength=240, justify="left", anchor="w")
        self.desc.pack(fill="x", padx=12, pady=(4, 8))
        self.ent = {}
        for c in self.codes():
            ctk.CTkLabel(right, text="Khối " + c, font=F(12), anchor="w").pack(fill="x", padx=12)
            e = ctk.CTkEntry(right, font=F(13))
            e.pack(fill="x", padx=12, pady=(0, 6))
            self.ent[c] = e
        ctk.CTkButton(right, text="Ghi", fg_color=RED, hover_color=RED_H, command=self._apply).pack(fill="x", padx=12, pady=8)
        ctk.CTkButton(right, text="＋ Thêm khối", fg_color=NAVY, hover_color=NAVY_H, command=self._add).pack(fill="x", padx=12)
        ctk.CTkButton(right, text="Xóa khối", fg_color="transparent", border_width=1, border_color=RED, text_color=RED,
                      hover_color=("#FDE2E2", "#4A2A2A"), command=self._delk).pack(fill="x", padx=12, pady=6)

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
        self.app.settings_changed()

    def _add(self):
        d = ctk.CTkInputDialog(text="Mã khối mới (VD MTTQ). Thông số sao chép từ khối NN:", title=APP_TITLE)
        name = (d.get_input() or "").strip().upper()
        if not name or name in self.s["profiles"]:
            return
        self.s["profiles"][name] = dict(self.s["profiles"].get("NN") or next(iter(self.s["profiles"].values())))
        self.build()
        self.app.settings_changed()

    def _delk(self):
        d = ctk.CTkInputDialog(text="Xóa khối nào? (%s)" % ", ".join(self.codes()), title=APP_TITLE)
        name = (d.get_input() or "").strip().upper()
        if name in self.s["profiles"] and len(self.s["profiles"]) > 1 and messagebox.askyesno(APP_TITLE, "Xóa khối %s?" % name):
            del self.s["profiles"][name]
            self.build()
            self.app.settings_changed()


class PageSettings(ctk.CTkFrame):
    def __init__(self, app):
        super().__init__(app.main, fg_color="transparent")
        self.app = app
        top = ctk.CTkFrame(self, fg_color="transparent")
        top.pack(fill="x", pady=(0, 10))
        ctk.CTkButton(top, text="💾  Lưu thiết đặt", fg_color=RED, hover_color=RED_H, font=F(13, "bold"), width=150,
                      command=app.save_settings).pack(side="left")
        for t, cmd in (("Nhập từ ThietDat.docx", app.import_docx), ("Xuất cấu hình", app.export_json),
                       ("Nhập cấu hình", app.import_json), ("Khôi phục mặc định", app.reset),
                       ("Mở thư mục", lambda: open_path(C.app_dir()))):
            ctk.CTkButton(top, text=t, fg_color="transparent", border_width=1, border_color=("#C9CFD8", "#4A5060"),
                          text_color=("#374151", "#D1D5DB"), hover_color=("#EEF1F5", "#2E3646"), font=F(12),
                          width=10, command=cmd).pack(side="left", padx=(8, 0))
        self.st = ctk.CTkLabel(top, text="", font=F(12))
        self.st.pack(side="right")
        self.tabs = None
        self.build()

    def build(self):
        if self.tabs:
            self.tabs.destroy()
        s = self.app.s
        self.tabs = ctk.CTkTabview(self, fg_color=CARD, corner_radius=14, segmented_button_selected_color=NAVY,
                                   segmented_button_selected_hover_color=NAVY_H)
        self.tabs.pack(fill="both", expand=True)
        for name in ("Cơ quan", "Người ký", "Loại văn bản", "Thông số thể thức"):
            self.tabs.add(name)
        RowEditor(self.tabs.tab("Cơ quan"), self.app, s["cq"], C.CQ_KEYS, C.CQ_LABELS, ("DONG_TREN", "TEN"),
                  ["MA", "KHOI", "TEN", "KY_HIEU", "TAP_THE"]).pack(fill="both", expand=True)
        RowEditor(self.tabs.tab("Người ký"), self.app, s["nk"], C.NK_KEYS, C.NK_LABELS, ("CHUC_VU",),
                  ["MA_CQ", "HO_TEN", "CHUC_VU", "HT_MAC_DINH"]).pack(fill="both", expand=True)
        RowEditor(self.tabs.tab("Loại văn bản"), self.app, s["loai"], C.LOAI_KEYS, C.LOAI_LABELS, ("KHUNG",),
                  ["KHOI", "TEN", "VIET_TAT", "KINH_GUI", "HIEN_TEN_LOAI"]).pack(fill="both", expand=True)
        ProfileEditor(self.tabs.tab("Thông số thể thức"), self.app).pack(fill="both", expand=True)

    def status(self, text, color):
        self.st.configure(text=text, text_color=color)

    def on_ctx(self):
        pass


class PageHelp(ctk.CTkScrollableFrame):
    def __init__(self, app):
        super().__init__(app.main, fg_color="transparent")
        self.app = app
        for title, body in HELP:
            c = Card(self, title)
            c.pack(fill="x", pady=(0, 10))
            ctk.CTkLabel(c, text=body % {"cfg": C.config_path()}, font=F(13), justify="left", anchor="w",
                         wraplength=900).pack(fill="x", padx=18, pady=(6, 14))

    def on_ctx(self):
        pass


HELP = [
    ("Phần mềm làm gì",
     "Soạn mới, định dạng và rà soát, sửa lỗi văn bản .docx đúng thể thức: văn bản Đảng theo Hướng dẫn số 05-HD/VPTW; "
     "văn bản chính quyền, đơn vị sự nghiệp, thôn theo Nghị định số 30/2020/NĐ-CP. Thể thức tự chọn theo khối của cơ quan. "
     "Không cần add-in, không cần macro; không gửi dữ liệu ra ngoài máy."),
    ("1. Chọn cơ quan, loại văn bản, người ký",
     "Ở thẻ phía trên mỗi trang. Hình thức “Tự động”: người đứng đầu ký trực tiếp hoặc thay mặt tập thể (T/M, TM.); "
     "cấp phó ký thay (K/T, KT.). Chọn cụ thể khi cần thừa lệnh, thừa ủy quyền, quyền."),
    ("2. Soạn văn bản mới",
     "Điền số, ngày, trích yếu, kính gửi, nội dung (bấm “Nạp khung mẫu” để có sẵn bố cục), nơi nhận → “Tạo văn bản”."),
    ("3. Xử lý văn bản (định dạng + sửa lỗi)",
     "Thêm một hoặc nhiều file, tích các việc cần làm ở “Tùy chọn xử lý” → “Xử lý văn bản”.\n"
     "• Định dạng: trang, nội dung, dựng lại tiêu đề, chữ ký, thêm phụ lục.\n"
     "• Tự sửa lỗi: từng nhóm lỗi an toàn là một ô tích. “Đánh dấu đỏ - xanh”: chữ sai đỏ gạch ngang, chữ sửa xanh liền sau; "
     "“Sửa thẳng”: thay luôn.\n"
     "• Kiểm tra: các lỗi cần người soạn xem lại được ghi nhận xét [TT] ở lề phải.\n"
     "File gốc giữ nguyên; kết quả lưu file mới đuôi _TT. Danh sách việc đã làm hiện ngay bên dưới."),
    ("4. Thiết đặt",
     "Sửa cơ quan, người ký, loại văn bản, thông số thể thức → “Lưu thiết đặt”.\n"
     "• Thêm thôn, chi bộ, trường: thẻ Cơ quan, chọn dòng mẫu (THON-MAU, CB-MAU, TRUONG-MAU) → “Nhân bản” → sửa Mã, Tên, Ký hiệu → “Ghi”; "
     "thẻ Người ký thêm người ký với đúng Mã cơ quan.\n"
     "• Dùng chung cho cả xã: “Xuất cấu hình”, gửi file .json cho máy khác bấm “Nhập cấu hình”.\n"
     "File cấu hình: %(cfg)s"),
    ("Lưu ý",
     "Phần mềm chỉ lo thể thức; nội dung, số liệu, căn cứ, thẩm quyền do người soạn chịu trách nhiệm. "
     "Đối chiếu thông số mặc định với HD 05-HD/VPTW, NĐ 30/2020/NĐ-CP và văn bản sửa đổi, thay thế (nếu có). "
     "Văn bản mật: xử lý theo quy định bảo vệ bí mật nhà nước."),
]


# ======================= Cua so chinh =======================
class App(ctk.CTk):
    def _set_icon(self):
        base = getattr(sys, "_MEIPASS", os.path.join(os.path.dirname(os.path.abspath(__file__)), ".."))
        ico = os.path.join(base, "assets", "icon.ico")
        try:
            if os.path.exists(ico) and sys.platform.startswith("win"):
                self.iconbitmap(ico)
                self.after(250, lambda: self.iconbitmap(ico))
        except Exception:
            pass

    def __init__(self):
        ctk.set_appearance_mode("light")
        ctk.set_default_color_theme("blue")
        super().__init__()
        self.title(APP_TITLE)
        self.geometry("1320x860")
        self.minsize(1100, 720)
        self.configure(fg_color=BG)
        self._set_icon()
        try:
            self.s = C.load()
        except Exception as e:
            messagebox.showerror(APP_TITLE, "File cấu hình lỗi, dùng thiết đặt mặc định.\n%s" % e)
            self.s = C.default_settings()
        self.dirty = False
        style_tree(self)
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(0, weight=1)
        self._sidebar()
        right = ctk.CTkFrame(self, fg_color="transparent")
        right.grid(row=0, column=1, sticky="nsew", padx=20, pady=16)
        right.grid_columnconfigure(0, weight=1)
        right.grid_rowconfigure(2, weight=1)
        self.title_row = ctk.CTkFrame(right, fg_color="transparent")
        self.title_row.grid(row=0, column=0, sticky="ew")
        self.page_title = ctk.CTkLabel(self.title_row, text="", font=F(22, "bold"), anchor="w")
        self.page_title.pack(side="left")
        self._ctx_card(right)
        self.main = ctk.CTkFrame(right, fg_color="transparent")
        self.main.grid(row=2, column=0, sticky="nsew")
        self.pages = {"new": PageNew(self), "proc": PageProcess(self), "set": PageSettings(self), "help": PageHelp(self)}
        self._fill(restore=True)
        self.show("proc")
        self.protocol("WM_DELETE_WINDOW", self._close)

    # --- thanh ben
    def _sidebar(self):
        sb = ctk.CTkFrame(self, width=230, corner_radius=0, fg_color=SIDE)
        sb.grid(row=0, column=0, sticky="nsw")
        sb.grid_propagate(False)
        logo = ctk.CTkFrame(sb, fg_color="transparent")
        logo.pack(fill="x", padx=18, pady=(22, 26))
        ctk.CTkLabel(logo, text="★", font=F(26, "bold"), text_color=GOLD, fg_color=RED, width=44, height=44,
                     corner_radius=10).pack(side="left")
        t = ctk.CTkFrame(logo, fg_color="transparent")
        t.pack(side="left", padx=10)
        ctk.CTkLabel(t, text="THỂ THỨC", font=F(16, "bold"), text_color="white", anchor="w").pack(anchor="w")
        ctk.CTkLabel(t, text="VĂN BẢN", font=F(12, "bold"), text_color=GOLD, anchor="w").pack(anchor="w")
        self.nav = {}
        for key, icon, text in (("new", "✎", "Soạn văn bản mới"), ("proc", "⚙", "Xử lý văn bản"),
                                ("set", "☰", "Thiết đặt"), ("help", "?", "Hướng dẫn")):
            b = ctk.CTkButton(sb, text="  %s    %s" % (icon, text), anchor="w", height=44, corner_radius=10,
                              font=F(14), fg_color="transparent", text_color="#D7DEEA", hover_color=SIDE_H,
                              command=lambda k=key: self.show(k))
            b.pack(fill="x", padx=12, pady=3)
            self.nav[key] = b
        bottom = ctk.CTkFrame(sb, fg_color="transparent")
        bottom.pack(side="bottom", fill="x", padx=18, pady=18)
        self.dark = ctk.CTkSwitch(bottom, text="Giao diện tối", font=F(12), text_color="#D7DEEA",
                                  progress_color=RED, command=self._toggle_dark)
        self.dark.pack(anchor="w")
        ctk.CTkLabel(bottom, text="Phiên bản %s" % VERSION, font=F(11), text_color="#8C97AB").pack(anchor="w", pady=(10, 0))
        self.toast_lbl = ctk.CTkLabel(bottom, text="", font=F(12), text_color=GOLD, wraplength=190, justify="left")
        self.toast_lbl.pack(anchor="w", pady=(8, 0))

    TITLES = {"new": "Soạn văn bản mới", "proc": "Xử lý văn bản: định dạng và sửa lỗi",
              "set": "Thiết đặt", "help": "Hướng dẫn sử dụng"}

    def show(self, key):
        for k, p in self.pages.items():
            p.pack_forget()
            self.nav[k].configure(fg_color="transparent", text_color="#D7DEEA")
        self.pages[key].pack(fill="both", expand=True)
        self.nav[key].configure(fg_color=RED, text_color="white")
        self.page_title.configure(text=self.TITLES[key])
        if key in ("new", "proc"):
            self.ctx_card.grid()
            self.badge.pack(side="right")
        else:
            self.ctx_card.grid_remove()
            self.badge.pack_forget()

    def _toggle_dark(self):
        dark = bool(self.dark.get())
        ctk.set_appearance_mode("dark" if dark else "light")
        style_tree(self, dark)
        self.pages["proc"].tag_colors(dark)

    def toast(self, text):
        self.toast_lbl.configure(text="✓ " + text)
        self.after(6000, lambda: self.toast_lbl.configure(text=""))

    # --- the chon co quan
    def _ctx_card(self, parent):
        c = ctk.CTkFrame(parent, fg_color=CARD, corner_radius=14)
        c.grid(row=1, column=0, sticky="ew", pady=(10, 14))
        self.ctx_card = c
        g = ctk.CTkFrame(c, fg_color="transparent")
        g.pack(fill="x", padx=16, pady=12)
        g.columnconfigure((0, 1, 2, 3), weight=1)
        self.cb = {}
        for i, (k, lb) in enumerate((("cq", "Cơ quan ban hành"), ("loai", "Loại văn bản"), ("nk", "Người ký"),
                                     ("ht", "Hình thức ký"))):
            ctk.CTkLabel(g, text=lb, font=F(12), text_color=MUTED, anchor="w").grid(row=0, column=i, sticky="w", padx=6)
            cb = ctk.CTkComboBox(g, values=[], state="readonly", font=F(13), dropdown_font=F(13), height=34,
                                 button_color=NAVY, button_hover_color=NAVY_H, border_color=("#D5DAE1", "#3A3F4B"),
                                 command=lambda v, kk=k: self._changed(kk))
            cb.grid(row=1, column=i, sticky="ew", padx=6)
            self.cb[k] = cb
        self.badge = ctk.CTkLabel(self.title_row, text="", font=F(12, "bold"), text_color="white", corner_radius=8, height=28)
        self.badge.pack(side="right")

    def _set_cb(self, k, values, idx):
        cb = self.cb[k]
        cb.configure(values=values or [""])
        cb.configure(state="normal")
        cb.set(values[idx] if values and 0 <= idx < len(values) else "")
        cb.configure(state="readonly")

    def _fill(self, restore=False):
        ch = self.s.get("chon", {})
        self.cq_vals = ["%s  [%s]" % (C.join_lines(c.get("TEN")), c.get("MA")) for c in self.s["cq"]]
        i = ch.get("cq", 0) if restore else self._idx("cq", self.cq_vals)
        self._set_cb("cq", self.cq_vals, i if 0 <= i < len(self.cq_vals) else 0)
        self._set_cb("ht", C.HT_LABELS, ch.get("ht", 0) if 0 <= ch.get("ht", 0) < 8 else 0)
        self._cq_changed(ch.get("loai", ""), ch.get("nk", -1))

    def _idx(self, k, vals):
        v = self.cb[k].get()
        return vals.index(v) if v in vals else -1

    def _cq_changed(self, keep_loai=None, keep_nk=None):
        cq = self.cur_cq()
        old = keep_loai if keep_loai is not None else (self.cur_loai() or {}).get("TEN", "")
        self.loais = C.loai_for(self.s, cq) if cq else []
        self.loai_vals = [x.get("TEN") for x in self.loais]
        self._set_cb("loai", self.loai_vals, next((i for i, x in enumerate(self.loais) if x.get("TEN") == old), 0))
        self.nks = C.nk_for(self.s, cq) if cq else []
        self.nk_vals = ["%d. %s - %s" % (i + 1, x.get("HO_TEN"), C.join_lines(x.get("CHUC_VU"))) for i, x in enumerate(self.nks)]
        k = keep_nk if (keep_nk is not None and 0 <= keep_nk < len(self.nks)) else 0
        self._set_cb("nk", self.nk_vals, k)
        khoi = (cq or {}).get("KHOI", "").upper()
        txt, col = {"DANG": ("  Đảng · HD 05-HD/VPTW  ", RED), "NN": ("  Nhà nước · NĐ 30/2020/NĐ-CP  ", NAVY)}.get(
            khoi, ("  Khối %s  " % khoi, "#6B7280"))
        self.badge.configure(text=txt, fg_color=col)
        self._store()

    def _changed(self, k):
        if k == "cq":
            self._cq_changed()
        else:
            self._store()

    def _store(self):
        self.s["chon"] = {"cq": self._idx("cq", self.cq_vals), "loai": (self.cur_loai() or {}).get("TEN", ""),
                          "nk": self._idx("nk", getattr(self, "nk_vals", [])), "ht": max(0, self._idx("ht", C.HT_LABELS))}
        self.persist()
        for p in getattr(self, "pages", {}).values():
            p.on_ctx()

    def persist(self):
        try:
            C.save(self.s)
        except Exception:
            pass

    def cur_cq(self):
        i = self._idx("cq", self.cq_vals)
        return self.s["cq"][i] if 0 <= i < len(self.s["cq"]) else None

    def cur_loai(self):
        i = self._idx("loai", getattr(self, "loai_vals", []))
        return self.loais[i] if i >= 0 else None

    def cur_nk(self):
        i = self._idx("nk", getattr(self, "nk_vals", []))
        return self.nks[i] if i >= 0 else None

    def ctx(self, need_nk=True):
        cq, lo, nk = self.cur_cq(), self.cur_loai(), self.cur_nk()
        if not cq:
            messagebox.showwarning(APP_TITLE, "Chưa chọn cơ quan ban hành.")
            return None
        if (cq.get("KHOI") or "").upper() not in self.s["profiles"]:
            messagebox.showwarning(APP_TITLE, "Khối “%s” chưa có trong Thông số thể thức (Thiết đặt)." % cq.get("KHOI"))
            return None
        if not lo:
            messagebox.showwarning(APP_TITLE, "Chưa có loại văn bản cho khối %s (Thiết đặt > Loại văn bản)." % cq.get("KHOI"))
            return None
        if need_nk and not nk:
            messagebox.showwarning(APP_TITLE, "Cơ quan này chưa khai báo người ký (Thiết đặt > Người ký).")
            return None
        return C.Ctx(self.s, cq, lo, nk or {}, max(0, self._idx("ht", C.HT_LABELS)))

    # --- thiet dat
    def settings_changed(self):
        self.dirty = True
        self.pages["set"].status("● Có thay đổi chưa lưu", RED)

    def save_settings(self):
        try:
            C.save(self.s)
        except Exception as e:
            return messagebox.showerror(APP_TITLE, "Không lưu được: %s" % e)
        self.dirty = False
        self.pages["set"].status("✓ Đã lưu " + datetime.datetime.now().strftime("%H:%M"), ("#1A7F37", "#4ADE80"))
        self._fill()

    def _replace(self, s):
        self.s.clear()
        self.s.update(s)
        self.pages["set"].build()
        self.save_settings()

    def import_docx(self):
        p = filedialog.askopenfilename(title="Chọn ThietDat.docx", filetypes=[("Word", "*.docx")])
        if not p:
            return
        try:
            s = C.import_thietdat(p)
        except Exception as e:
            return messagebox.showerror(APP_TITLE, "Không đọc được: %s" % e)
        if messagebox.askyesno(APP_TITLE, "Thay toàn bộ thiết đặt bằng dữ liệu trong file?\n(%d cơ quan, %d người ký, %d loại văn bản)"
                               % (len(s["cq"]), len(s["nk"]), len(s["loai"]))):
            self._replace(s)

    def export_json(self):
        p = filedialog.asksaveasfilename(title="Xuất cấu hình", defaultextension=".json", initialfile="TheThucVB_cauhinh.json",
                                         filetypes=[("Cấu hình", "*.json")])
        if p:
            C.save(self.s, p)
            self.toast("Đã xuất cấu hình")

    def import_json(self):
        p = filedialog.askopenfilename(title="Nhập cấu hình", filetypes=[("Cấu hình", "*.json")])
        if not p:
            return
        try:
            s = C.load(p)
        except Exception as e:
            return messagebox.showerror(APP_TITLE, "File không hợp lệ: %s" % e)
        if messagebox.askyesno(APP_TITLE, "Thay toàn bộ thiết đặt bằng file này?"):
            self._replace(s)

    def reset(self):
        if messagebox.askyesno(APP_TITLE, "Khôi phục thiết đặt mặc định? Mọi thay đổi sẽ mất."):
            self._replace(C.default_settings())

    def _close(self):
        if self.dirty and messagebox.askyesno(APP_TITLE, "Thiết đặt có thay đổi chưa lưu. Lưu trước khi thoát?"):
            self.save_settings()
        self.destroy()


def main():
    App().mainloop()
