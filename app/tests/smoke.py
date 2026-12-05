"""Kiem tra nhanh: tao van ban cho moi co quan/loai, dinh dang va ra soat."""
import os
import sys
import tempfile

sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))
from docx import Document  # noqa: E402
from ttvb import config, engine, raloi  # noqa: E402

s = config.default_settings()
out = tempfile.mkdtemp()
n = 0
for cq in s["cq"]:
    for lo in config.loai_for(s, cq):
        for nk in config.nk_for(s, cq):
            ctx = config.Ctx(s, cq, lo, nk, 0)
            doc = engine.build_new(ctx, {"so": "5", "trich_yeu": ["Thử nghiệm"], "kinh_gui": ["A", "B"]})
            p = os.path.join(out, "%d.docx" % n)
            doc.save(p)
            d2 = Document(p)
            ctx.warnings = []
            engine.format_doc(d2, ctx, True, True, True)
            engine.add_phu_luc(d2, ctx)
            raloi.check(d2, ctx, "sua_danh_dau")
            d2.save(p)
            Document(p)
            n += 1
print("OK", n, "van ban")
