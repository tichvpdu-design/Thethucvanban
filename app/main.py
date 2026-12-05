"""Phan mem The thuc van ban - diem khoi chay."""
import os
import sys
import traceback


def _log_crash():
    try:
        base = os.environ.get("APPDATA") or os.path.expanduser("~")
        p = os.path.join(base, "TheThucVB", "loi.log")
        os.makedirs(os.path.dirname(p), exist_ok=True)
        with open(p, "a", encoding="utf-8") as f:
            f.write(traceback.format_exc() + "\n")
        return p
    except Exception:
        return None


if __name__ == "__main__":
    try:
        from ttvb.gui import main
        main()
    except Exception:
        p = _log_crash()
        try:
            import tkinter.messagebox as mb
            mb.showerror("Thể thức văn bản", "Phần mềm gặp lỗi và phải đóng.\nChi tiết lưu tại: %s" % p)
        except Exception:
            pass
        raise
