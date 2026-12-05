#!/usr/bin/env python3
"""Tao file ThietDat.docx (4 bang) cho add-in The thuc van ban."""
import sys
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.section import WD_ORIENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

FONT = "Times New Roman"
OUT = sys.argv[1]

# ---------------- BANG 1: THONG SO THE THUC ----------------
PROFILE = [
    # ma, y nghia, DANG, NN
    ("FONT", "Phông chữ toàn văn bản", "Times New Roman", "Times New Roman"),
    ("LE_TREN", "Lề trên (mm)", "20", "20"),
    ("LE_DUOI", "Lề dưới (mm)", "20", "20"),
    ("LE_TRAI", "Lề trái (mm)", "30", "30"),
    ("LE_PHAI", "Lề phải (mm)", "15", "20"),
    ("KC_DAU_TRANG", "Khoảng cách từ mép trên đến số trang (mm)", "10", "12,7"),
    ("CO_SO_TRANG", "Cỡ chữ số trang (giữa lề trên, không hiện ở trang 1)", "14", "13"),
    ("CO_CHU", "Cỡ chữ nội dung", "14", "14"),
    ("GIAN_DONG", "Giãn dòng nội dung: ghi “18pt” = chính xác 18pt; ghi “1,1” = bội số 1,1 dòng; “1” = dòng đơn", "18pt", "1,1"),
    ("CACH_TRUOC", "Cách đoạn trước (pt)", "6", "6"),
    ("CACH_SAU", "Cách đoạn sau (pt)", "0", "0"),
    ("LUI_DAU_DONG", "Lùi đầu dòng (cm)", "1", "1,27"),
    ("DAM_DE_MUC_LA_MA", "Tự in đậm đề mục La Mã in hoa (I. II. ...) khi định dạng", "CÓ", "CÓ"),
    ("CO_GOC_TRAI", "Cỡ chữ góc trái (cấp trên, tên cơ quan, số ký hiệu)", "14", "13"),
    ("RONG_COT_TRAI", "Bề rộng cột trái của bảng tiêu đề (cm)", "7", "6,5"),
    ("DAU_SAO", "Dấu dưới tên cơ quan (để trống nếu không dùng)", "*", ""),
    ("KE_DUOI_CO_QUAN", "Kẻ ngang dưới tên cơ quan: tỷ lệ so với độ dài tên cơ quan (0 = không kẻ)", "0", "0,4"),
    ("TIEU_DE_1", "Tiêu đề góc phải, dòng 1", "ĐẢNG CỘNG SẢN VIỆT NAM", "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM"),
    ("CO_TIEU_DE_1", "Cỡ chữ tiêu đề dòng 1", "15", "13"),
    ("TIEU_DE_2", "Tiêu đề góc phải, dòng 2 (tiêu ngữ)", "", "Độc lập - Tự do - Hạnh phúc"),
    ("CO_TIEU_DE_2", "Cỡ chữ tiêu đề dòng 2", "", "14"),
    ("KIEU_GACH_TIEU_DE", "Kiểu gạch tiêu đề: GACHCHAN (gạch chân chữ) hoặc KENGANG (đường kẻ ngang dưới, dài bằng dòng chữ)", "GACHCHAN", "KENGANG"),
    ("CAN_TIEU_DE", "Căn tiêu đề và ngày tháng ở cột phải: PHAI hoặc GIUA", "PHAI", "GIUA"),
    ("NGAY_CUNG_HANG_SO", "Ngày tháng nằm cùng hàng với số ký hiệu (bảng tiêu đề 2 hàng)", "KHÔNG", "CÓ"),
    ("CO_NGAY", "Cỡ chữ địa danh, ngày tháng (in nghiêng)", "14", "14"),
    ("TIEN_TO_SO", "Chữ trước số văn bản", "Số", "Số:"),
    ("MAU_KY_HIEU", "Mẫu số, ký hiệu: {SO} số; {LOAI} viết tắt tên loại; {CQ} ký hiệu cơ quan", "{SO}-{LOAI}/{CQ}", "{SO}/{LOAI}-{CQ}"),
    ("MAU_KY_HIEU_CV", "Mẫu số, ký hiệu của công văn", "{SO}-CV/{CQ}", "{SO}/{CQ}"),
    ("TIEN_TO_TRICH_YEU_CV", "Chữ mở đầu trích yếu công văn", "về việc", "V/v"),
    ("CO_TRICH_YEU_CV", "Cỡ chữ trích yếu công văn", "12", "13"),
    ("TRICH_YEU_CV_NGHIENG", "Trích yếu công văn in nghiêng", "CÓ", "KHÔNG"),
    ("TRUOC_TEN_LOAI", "Khoảng cách trước tên loại văn bản (pt)", "12", "12"),
    ("CO_TEN_LOAI", "Cỡ chữ tên loại văn bản (BÁO CÁO, KẾ HOẠCH...)", "16", "14"),
    ("CO_TRICH_YEU", "Cỡ chữ trích yếu dưới tên loại (in đậm)", "14", "14"),
    ("GIAN_DONG_TIEU_DE", "Giãn dòng tên loại và trích yếu", "18pt", "1"),
    ("KIEU_KE_TRICH_YEU", "Dưới trích yếu: ghi “-----” để in dòng gạch, hoặc KENGANG để kẻ đường ngang", "-----", "KENGANG"),
    ("KE_TRICH_YEU_TY_LE", "Độ dài đường kẻ dưới trích yếu so với dòng trích yếu dài nhất (NĐ 30: 1/3 đến 1/2)", "0", "0,4"),
    ("KINH_GUI_NGHIENG", "Chữ “Kính gửi:”, “Kính trình:” in nghiêng", "CÓ", "KHÔNG"),
    ("CO_KINH_GUI", "Cỡ chữ phần Kính gửi", "14", "14"),
    ("QH_THAY_MAT", "Ký hiệu thay mặt", "T/M", "TM."),
    ("QH_KY_THAY", "Ký hiệu ký thay", "K/T", "KT."),
    ("QH_THUA_LENH", "Ký hiệu thừa lệnh", "T/L", "TL."),
    ("QH_THUA_UY_QUYEN", "Ký hiệu thừa ủy quyền (để trống nếu không dùng)", "", "TUQ."),
    ("QH_QUYEN", "Ký hiệu quyền (cấp trưởng)", "Q.", "Q."),
    ("THUA_LENH_THEO", "Thừa lệnh ghi theo: TAPTHE (T/L BAN THƯỜNG VỤ) hoặc DAU (TL. CHỦ TỊCH)", "TAPTHE", "DAU"),
    ("KY_THAY_TRONG_TAP_THE", "Cấp phó của tập thể lãnh đạo ký: CÓ = TM. + KT. (kiểu UBND); KHÔNG = T/M + chức vụ (kiểu Đảng)", "KHÔNG", "CÓ"),
    ("CHUC_VU_DAM", "Chức vụ nằm dưới dòng T/M, K/T, T/L in đậm", "KHÔNG", "CÓ"),
    ("CO_CHU_KY", "Cỡ chữ khối chữ ký", "14", "14"),
    ("DONG_TRONG_CHU_KY", "Số dòng trống để ký", "6", "6"),
    ("RONG_COT_NOI_NHAN", "Bề rộng cột Nơi nhận (cm)", "8", "7,5"),
    ("NOI_NHAN_CHU", "Chữ “Nơi nhận”", "Nơi nhận:", "Nơi nhận:"),
    ("NOI_NHAN_CO", "Cỡ chữ “Nơi nhận:”", "14", "12"),
    ("NOI_NHAN_KIEU", "Kiểu chữ “Nơi nhận:”: GACHCHAN, DAM, NGHIENG (ghép được: DAM NGHIENG)", "GACHCHAN", "DAM NGHIENG"),
    ("NOI_NHAN_DONG_CO", "Cỡ chữ các dòng nơi nhận", "12", "11"),
    ("CO_CHU_THICH", "Cỡ chữ chú thích cuối trang", "10", "10"),
    ("PHU_LUC_SO", "Đánh số phụ lục: 01 (Phụ lục 01, 02) hoặc I (Phụ lục I, II)", "01", "I"),
    ("KET_THUC", "Dấu kết thúc nội dung (để rà soát)", "./.", "./."),
    ("KIEM_TRA_SO_0", "Rà soát: số dưới 10 phải thêm 0 (06 hội nghị)", "CÓ", "KHÔNG"),
    ("KIEM_TRA_VAN_PHONG", "Rà soát: từ ngữ cảm tính (hết sức, vô cùng...)", "CÓ", "CÓ"),
]

# ---------------- BANG 2: CO QUAN ----------------
CQ_COLS = ["Mã cơ quan", "Khối (mã cột Bảng 1)", "Dòng trên: cấp trên trực tiếp / cơ quan chủ quản (in thường)",
           "Tên cơ quan ban hành (in đậm; Enter để xuống dòng)", "Ký hiệu cơ quan", "Địa danh",
           "Tên đầy đủ (dùng trong câu, dòng Kèm theo)", "Tập thể lãnh đạo (dùng cho T/M, TM.)",
           "Chức vụ người đứng đầu", "Dòng lưu (nơi nhận)"]
CQ = [
    ["ĐU", "DANG", "ĐẢNG BỘ TỈNH LÀO CAI", "ĐẢNG ỦY XÃ Y TÝ", "ĐU", "Y Tý", "Ban Thường vụ Đảng ủy xã Y Tý", "BAN THƯỜNG VỤ", "BÍ THƯ", "Lưu Văn phòng Đảng ủy"],
    ["BXDĐ", "DANG", "ĐẢNG ỦY XÃ Y TÝ", "BAN XÂY DỰNG ĐẢNG", "BXDĐ", "Y Tý", "Ban Xây dựng Đảng Đảng ủy xã Y Tý", "", "TRƯỞNG BAN", "Lưu Ban XDĐ"],
    ["VPĐU", "DANG", "ĐẢNG ỦY XÃ Y TÝ", "VĂN PHÒNG", "VPĐU", "Y Tý", "Văn phòng Đảng ủy xã Y Tý", "", "CHÁNH VĂN PHÒNG", "Lưu Văn phòng Đảng ủy"],
    ["UBKT", "DANG", "ĐẢNG ỦY XÃ Y TÝ", "ỦY BAN KIỂM TRA", "UBKT", "Y Tý", "Ủy ban Kiểm tra Đảng ủy xã Y Tý", "ỦY BAN KIỂM TRA", "CHỦ NHIỆM", "Lưu UBKT"],
    ["CB-MAU", "DANG", "ĐẢNG BỘ XÃ Y TÝ", "CHI BỘ THÔN ...", "CB", "Y Tý", "Chi bộ thôn ...", "CHI BỘ", "BÍ THƯ", "Lưu Chi bộ"],
    ["HĐND", "NN", "", "HỘI ĐỒNG NHÂN DÂN\nXÃ Y TÝ", "HĐND", "Y Tý", "Hội đồng nhân dân xã Y Tý", "HỘI ĐỒNG NHÂN DÂN", "CHỦ TỊCH", "Lưu: VT"],
    ["UBND", "NN", "", "ỦY BAN NHÂN DÂN\nXÃ Y TÝ", "UBND", "Y Tý", "Ủy ban nhân dân xã Y Tý", "ỦY BAN NHÂN DÂN", "CHỦ TỊCH", "Lưu: VT"],
    ["TYT", "NN", "UBND XÃ Y TÝ", "TRẠM Y TẾ", "TYT", "Y Tý", "Trạm Y tế Y Tý", "", "GIÁM ĐỐC", "Lưu: TYT"],
    ["TRUONG-MAU", "NN", "UBND XÃ Y TÝ", "TRƯỜNG ...", "...", "Y Tý", "Trường ...", "", "HIỆU TRƯỞNG", "Lưu: VT"],
    ["THON-MAU", "NN", "UBND XÃ Y TÝ", "THÔN ...", "...", "Y Tý", "Thôn ...", "", "TRƯỞNG THÔN", "Lưu: Thôn"],
]

# ---------------- BANG 3: NGUOI KY ----------------
NK_COLS = ["Mã cơ quan (Bảng 2)", "Họ và tên", "Chức vụ ghi ở chữ ký (in hoa; Enter để xuống dòng)",
           "Hình thức ký mặc định khi chọn “Tự động”: TT, TM, KT, TMKT, TL, TUQ, Q (để trống = tự xác định)"]
NK = [
    ["ĐU", "Tô Văn Thanh", "BÍ THƯ", ""],
    ["ĐU", "Cao Văn Văn", "PHÓ BÍ THƯ THƯỜNG TRỰC", ""],
    ["ĐU", "Nguyễn Tố Loan", "CHÁNH VĂN PHÒNG", "TL"],
    ["BXDĐ", "Phạm Ngọc Quý", "TRƯỞNG BAN", ""],
    ["BXDĐ", "Trần Văn Thắng", "PHÓ TRƯỞNG BAN", ""],
    ["VPĐU", "Nguyễn Tố Loan", "CHÁNH VĂN PHÒNG", ""],
    ["UBKT", "...", "CHỦ NHIỆM", ""],
    ["CB-MAU", "...", "BÍ THƯ", ""],
    ["CB-MAU", "...", "PHÓ BÍ THƯ", ""],
    ["HĐND", "...", "CHỦ TỊCH", ""],
    ["HĐND", "...", "PHÓ CHỦ TỊCH", ""],
    ["UBND", "...", "CHỦ TỊCH", ""],
    ["UBND", "...", "PHÓ CHỦ TỊCH", ""],
    ["TYT", "Trang Thó Giờ", "GIÁM ĐỐC", ""],
    ["TRUONG-MAU", "...", "HIỆU TRƯỞNG", ""],
    ["TRUONG-MAU", "...", "PHÓ HIỆU TRƯỞNG", ""],
    ["THON-MAU", "...", "TRƯỞNG THÔN", ""],
]

# ---------------- BANG 4: LOAI VAN BAN ----------------
LOAI_COLS = ["Khối (DANG, NN; nhiều khối cách nhau dấu phẩy)", "Tên loại văn bản", "Viết tắt (ký hiệu)",
             "Kính gửi / Kính trình (để trống nếu không có)", "Có tên loại ở đầu văn bản (CÓ/KHÔNG)",
             "Dòng đầu nơi nhận", "Khung nội dung khi tạo mới (mỗi dòng một đoạn)"]

LOAI = [
    ["DANG", "Công văn", "CV", "Kính gửi", "KHÔNG", "Như trên",
     "Thực hiện ..., {TEN_DAY_DU} đề nghị ... thực hiện một số nội dung sau:\n**1. ...**\n- ...\n**2. ...**\n- ...\nĐề nghị ... quan tâm thực hiện, gửi kết quả về ... trước ngày .../."],
    ["DANG", "Báo cáo", "BC", "", "CÓ", "",
     "Thực hiện ..., {TEN_DAY_DU} báo cáo ... như sau:\n[D]I. KẾT QUẢ THỰC HIỆN\n[D]1. ...\n...\n[D]II. HẠN CHẾ, KHÓ KHĂN VÀ NGUYÊN NHÂN\n...\n[D]III. PHƯƠNG HƯỚNG, NHIỆM VỤ TRỌNG TÂM\n...\n[D]IV. ĐỀ XUẤT, KIẾN NGHỊ\n...\nTrên đây là Báo cáo ... của {TEN_DAY_DU}./."],
    ["DANG", "Tờ trình", "TTr", "Kính trình", "CÓ", "Như kính trình",
     "Căn cứ ...;\nXét ...,\n{TEN_DAY_DU} kính trình ... xem xét, ... ./."],
    ["DANG", "Quyết định", "QĐ", "", "CÓ", "Như Điều ...",
     "- Căn cứ Điều lệ Đảng Cộng sản Việt Nam;\n- Căn cứ ...;\n- Xét đề nghị của ... tại Tờ trình số ...,\n[G]... QUYẾT ĐỊNH\n**Điều 1.** ...\n**Điều 2.** ...\n**Điều 3.** ... chịu trách nhiệm thi hành Quyết định này./."],
    ["DANG", "Kế hoạch", "KH", "", "CÓ", "",
     "Thực hiện ..., {TEN_DAY_DU} ban hành Kế hoạch thực hiện như sau:\n[D]I. MỤC ĐÍCH, YÊU CẦU\n[D]1. Mục đích\n...\n[D]2. Yêu cầu\n...\n[D]II. NỘI DUNG, NHIỆM VỤ\n...\n[D]III. TỔ CHỨC THỰC HIỆN\n... ./."],
    ["DANG", "Thông báo", "TB", "", "CÓ", "", "...\n... ./."],
    ["DANG", "Nghị quyết", "NQ", "", "CÓ", "", "...\n... ./."],
    ["DANG", "Kết luận", "KL", "", "CÓ", "", "...\n... ./."],
    ["DANG", "Chương trình", "CTr", "", "CÓ", "", "...\n... ./."],
    ["DANG", "Hướng dẫn", "HD", "", "CÓ", "", "...\n... ./."],
    ["NN", "Công văn", "CV", "Kính gửi", "KHÔNG", "Như trên",
     "Thực hiện ..., {TEN_DAY_DU} ...:\n1. ...\n2. ...\n... ./."],
    ["NN", "Báo cáo", "BC", "", "CÓ", "",
     "Thực hiện ..., {TEN_DAY_DU} báo cáo ... như sau:\n[D]I. KẾT QUẢ THỰC HIỆN\n...\n[D]II. TỒN TẠI, HẠN CHẾ VÀ NGUYÊN NHÂN\n...\n[D]III. PHƯƠNG HƯỚNG, NHIỆM VỤ\n...\n[D]IV. ĐỀ XUẤT, KIẾN NGHỊ\n...\nTrên đây là Báo cáo ... của {TEN_DAY_DU}./."],
    ["NN", "Tờ trình", "TTr", "Kính gửi", "CÓ", "Như trên",
     "Căn cứ ...;\n...\n{TEN_DAY_DU} kính trình ... xem xét, quyết định./."],
    ["NN", "Quyết định", "QĐ", "", "CÓ", "Như Điều ...",
     "[G]... (THẨM QUYỀN BAN HÀNH)\n[N]Căn cứ ...;\n[N]Căn cứ ...;\n[N]Theo đề nghị của ....\n[G]QUYẾT ĐỊNH:\n**Điều 1.** ...\n**Điều 2.** ...\n**Điều 3.** ... chịu trách nhiệm thi hành Quyết định này./."],
    ["NN", "Kế hoạch", "KH", "", "CÓ", "",
     "Căn cứ ...;\n{TEN_DAY_DU} xây dựng Kế hoạch ..., cụ thể như sau:\n[D]I. MỤC ĐÍCH, YÊU CẦU\n[D]1. Mục đích\n...\n[D]2. Yêu cầu\n...\n[D]II. NỘI DUNG\n...\n[D]III. TỔ CHỨC THỰC HIỆN\n... ./."],
    ["NN", "Thông báo", "TB", "", "CÓ", "", "...\n... ./."],
    ["NN", "Giấy mời", "GM", "", "CÓ", "", "{TEN_DAY_DU} trân trọng kính mời: ...\nTới dự: ...\nThời gian: ...\nĐịa điểm: ...\nRất mong ... tham dự./."],
    ["NN", "Chương trình", "CTr", "", "CÓ", "", "...\n... ./."],
    ["NN", "Hướng dẫn", "HD", "", "CÓ", "", "...\n... ./."],
]


def shade(cell, color):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear"); shd.set(qn("w:color"), "auto"); shd.set(qn("w:fill"), color)
    tcPr.append(shd)


def repeat_header(row):
    trPr = row._tr.get_or_add_trPr()
    el = OxmlElement("w:tblHeader"); el.set(qn("w:val"), "true"); trPr.append(el)


def set_cell(cell, text, bold=False, size=11, align=None, color=None):
    cell.text = ""
    lines = text.split("\n") if text else [""]
    for k, line in enumerate(lines):
        p = cell.paragraphs[0] if k == 0 else cell.add_paragraph()
        p.paragraph_format.space_after = Pt(0)
        if align is not None:
            p.alignment = align
        r = p.add_run(line)
        r.font.name = FONT; r.font.size = Pt(size); r.bold = bold
        r._element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
        if color:
            r.font.color.rgb = RGBColor.from_string(color)


def para(doc, text, size=11, bold=False, italic=False, align=None, before=0, after=4):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(before); p.paragraph_format.space_after = Pt(after)
    if align is not None:
        p.alignment = align
    r = p.add_run(text)
    r.font.name = FONT; r.font.size = Pt(size); r.bold = bold; r.italic = italic
    return p


def table(doc, cols, rows, widths, key_color="FFF2CC"):
    t = doc.add_table(rows=1 + len(rows), cols=len(cols))
    t.style = "Table Grid"; t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for k, c in enumerate(cols):
        set_cell(t.rows[0].cells[k], c, bold=True, size=10, align=WD_ALIGN_PARAGRAPH.CENTER)
        shade(t.rows[0].cells[k], "D9D9D9")
    repeat_header(t.rows[0])
    for i, row in enumerate(rows, 1):
        for k, v in enumerate(row):
            set_cell(t.rows[i].cells[k], v, size=11, bold=(k == 0))
            if k == 0:
                shade(t.rows[i].cells[k], key_color)
    t.autofit = False
    for col, w in zip(t.columns, widths):
        col.width = Cm(w)
    for row in t.rows:
        for c, w in zip(row.cells, widths):
            c.width = Cm(w)
    return t


def main():
    doc = Document()
    st = doc.styles["Normal"]; st.font.name = FONT; st.font.size = Pt(11)
    st.element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
    sec = doc.sections[0]
    sec.orientation = WD_ORIENT.LANDSCAPE
    sec.page_width, sec.page_height = Cm(29.7), Cm(21)
    for m in ("top_margin", "bottom_margin"):
        setattr(sec, m, Cm(1.5))
    sec.left_margin = sec.right_margin = Cm(1.5)

    para(doc, "THIẾT ĐẶT ADD-IN THỂ THỨC VĂN BẢN", 16, True, align=WD_ALIGN_PARAGRAPH.CENTER, after=2)
    para(doc, "(Đảng theo Hướng dẫn số 05-HD/VPTW; Nhà nước theo Nghị định số 30/2020/NĐ-CP)", 11, italic=True,
         align=WD_ALIGN_PARAGRAPH.CENTER, after=8)
    for line in [
        "Cách sửa: gõ trực tiếp vào các ô, bấm Lưu (Ctrl+S), rồi bấm “Nạp lại” trên thẻ THỂ THỨC VB.",
        "Không đổi thứ tự 4 bảng và thứ tự các cột. Được thêm dòng (Tab ở ô cuối hoặc chuột phải > Insert). "
        "Muốn tạm bỏ một dòng: gõ dấu # ở đầu ô thứ nhất.",
        "Trong một ô, bấm Enter để xuống dòng (VD tên cơ quan 2 dòng “ỦY BAN NHÂN DÂN” / “XÃ Y TÝ”).",
        "Thêm khối thể thức mới (VD Mặt trận Tổ quốc, đoàn thể): thêm một cột vào Bảng 1, đặt tên mã ở hàng đầu (VD MTTQ), "
        "rồi ghi mã đó ở cột Khối của cơ quan (Bảng 2) và của loại văn bản (Bảng 4).",
        "Chỗ “...” là thông tin chưa có: anh/chị điền tên người ký, tên thôn, trường... cho đúng thực tế.",
    ]:
        para(doc, "- " + line, 11, after=2)

    para(doc, "BẢNG 1. THÔNG SỐ THỂ THỨC THEO KHỐI", 13, True, before=10)
    para(doc, "Cột DANG: văn bản của Đảng (HD 05-HD/VPTW), đo theo mẫu thực tế của Đảng ủy xã Y Tý. "
              "Cột NN: văn bản hành chính nhà nước (NĐ 30/2020/NĐ-CP), đo theo mẫu UBND tỉnh và Trạm Y tế. "
              "Đối chiếu lại với văn bản gốc trước khi dùng chính thức.", 10, italic=True)
    table(doc, ["Mã thông số", "Ý nghĩa", "DANG", "NN"], [list(x) for x in PROFILE], [4.6, 12.0, 4.6, 5.5])

    para(doc, "BẢNG 2. CƠ QUAN BAN HÀNH", 13, True, before=12)
    para(doc, "Khối = mã cột ở Bảng 1. Cơ quan nào có “Tập thể lãnh đạo” thì người đứng đầu ký T/M (TM.) tập thể đó. "
              "Các dòng có chữ MAU là mẫu cho chi bộ, trường học, thôn: sao chép dòng, sửa mã và tên.", 10, italic=True)
    table(doc, CQ_COLS, CQ, [2.0, 1.6, 3.4, 3.4, 1.8, 1.6, 4.0, 3.0, 2.8, 3.0])

    para(doc, "BẢNG 3. NGƯỜI KÝ", 13, True, before=12)
    para(doc, "Một người ký cho nhiều cơ quan thì khai nhiều dòng (VD Chánh Văn phòng ký thừa lệnh Ban Thường vụ và ký "
              "trực tiếp văn bản của Văn phòng). Người ký có thể thay đổi: cập nhật khi có quyết định mới.", 10, italic=True)
    table(doc, NK_COLS, NK, [3.0, 5.0, 7.0, 11.6])

    para(doc, "BẢNG 4. LOẠI VĂN BẢN VÀ KHUNG NỘI DUNG", 13, True, before=12)
    para(doc, "Khung nội dung: mỗi dòng là một đoạn. Đầu dòng ghi [D] = in đậm; [N] = in nghiêng; [DN] = đậm nghiêng; "
              "[G] = căn giữa, in đậm; [C] = căn giữa; [S] = sát lề trái. Trong dòng: **chữ đậm**, __chữ nghiêng__. "
              "{TEN_DAY_DU} = tên đầy đủ của cơ quan; {NAM} = năm hiện tại. Dấu ... được tô vàng để điền.", 10, italic=True)
    table(doc, LOAI_COLS, LOAI, [2.2, 2.6, 1.8, 2.6, 2.2, 2.6, 12.6])
    doc.save(OUT)
    print("OK", OUT)


if __name__ == "__main__":
    main()
