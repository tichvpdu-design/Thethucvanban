#!/usr/bin/env python3
"""Tao HuongDan.docx cho add-in The thuc van ban."""
import sys
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn

FONT = "Times New Roman"
doc = Document()
st = doc.styles["Normal"]; st.font.name = FONT; st.font.size = Pt(13)
st.element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
sec = doc.sections[0]
sec.page_width, sec.page_height = Cm(21), Cm(29.7)
sec.top_margin = sec.bottom_margin = Cm(2); sec.left_margin = Cm(2.5); sec.right_margin = Cm(1.5)


def p(text, b=False, i=False, size=13, align=None, before=3, after=3, ind=0.0):
    para = doc.add_paragraph()
    f = para.paragraph_format
    f.space_before = Pt(before); f.space_after = Pt(after)
    if ind:
        f.first_line_indent = Cm(ind)
    if align is not None:
        para.alignment = align
    r = para.add_run(text); r.bold = b; r.italic = i; r.font.size = Pt(size); r.font.name = FONT
    return para


def h(text):
    p(text, b=True, size=14, before=10, after=4)


def items(lst):
    for x in lst:
        p("- " + x, ind=0.6)


def table(rows, widths):
    t = doc.add_table(rows=len(rows), cols=len(rows[0])); t.style = "Table Grid"; t.autofit = False
    for i, row in enumerate(rows):
        for k, v in enumerate(row):
            c = t.rows[i].cells[k]; c.text = ""
            r = c.paragraphs[0].add_run(v); r.font.size = Pt(12); r.font.name = FONT; r.bold = (i == 0)
            c.width = Cm(widths[k])
    for col, w in zip(t.columns, widths):
        col.width = Cm(w)


p("HƯỚNG DẪN SỬ DỤNG ADD-IN THỂ THỨC VĂN BẢN", b=True, size=16, align=WD_ALIGN_PARAGRAPH.CENTER, after=2)
p("(dùng trong Microsoft Word cho cơ quan Đảng, chính quyền, đơn vị sự nghiệp, chi bộ và thôn)", i=True,
  align=WD_ALIGN_PARAGRAPH.CENTER, after=10)

h("1. Add-in làm được gì")
items([
    "Tạo văn bản mới đúng thể thức: tiêu đề, số ký hiệu, ngày tháng, tên loại, trích yếu, Kính gửi, khung nội dung, nơi nhận, chữ ký.",
    "Tự chọn thể thức theo cơ quan: văn bản Đảng, chi bộ theo Hướng dẫn số 05-HD/VPTW; văn bản UBND, HĐND, trạm y tế, "
    "trường học, thôn theo Nghị định số 30/2020/NĐ-CP. Mỗi cơ quan tự khai báo trong file thiết đặt.",
    "Định dạng lại văn bản đang có: khổ giấy, lề, số trang, phông, cỡ chữ, giãn dòng, lùi đầu dòng, chú thích cuối trang.",
    "Dựng lại bảng tiêu đề và khối chữ ký theo người ký, hình thức ký (thay mặt, ký thay, thừa lệnh, thừa ủy quyền, quyền).",
    "Rà lỗi quy ước và đánh dấu bằng nhận xét; sửa nhanh nhóm lỗi an toàn.",
])

h("2. Cài đặt (làm một lần trên mỗi máy)")
items([
    "Yêu cầu: Windows, Microsoft Word bản cài trên máy (Office 365, 2019, 2021, 2016). Không chạy trên Word Online, WPS, máy Mac.",
    "Giải nén file TheThucVB.zip ra một thư mục (VD Desktop\\TheThucVB).",
    "Lưu và đóng tất cả cửa sổ Word.",
    "Bấm đúp file CaiDat.cmd. Cửa sổ đen hiện các bước 1/4 đến 4/4 và báo “CÀI ĐẶT XONG”.",
    "Mở Word: trên thanh công cụ có thẻ THỂ THỨC VB.",
])
p("Nếu không thấy thẻ THỂ THỨC VB:", b=True)
items([
    "Vào File > Options > Add-ins, ô Manage chọn Templates > Go: phải có TheThucVB.dotm và được đánh dấu.",
    "Vào File > Options > Trust Center > Trust Center Settings > Macro Settings: không chọn “Disable all macros without notification”. "
    "Add-in nằm trong thư mục STARTUP của Word là nơi tin cậy mặc định.",
    "Nếu báo lỗi khi cài liên quan VBProject: máy bị khóa macro theo chính sách của cơ quan, cần cán bộ CNTT mở quyền.",
])

h("3. Sử dụng hằng ngày")
p("Bước 1. Chọn trên thẻ THỂ THỨC VB:", b=True)
items([
    "Cơ quan: cơ quan ban hành văn bản (Đảng ủy, Ban Xây dựng Đảng, UBND, Trạm Y tế, chi bộ, thôn...).",
    "Loại VB: công văn, báo cáo, tờ trình, quyết định, kế hoạch... (danh sách thay đổi theo khối của cơ quan).",
    "Người ký: danh sách người ký của cơ quan đó.",
    "Hình thức: để “Tự động” thì người đứng đầu ký trực tiếp hoặc thay mặt tập thể, cấp phó ký thay. "
    "Chọn cụ thể khi cần thừa lệnh, thừa ủy quyền, quyền.",
])
p("Bước 2. Bấm nút cần dùng:", b=True)
table([
    ["Nút", "Tác dụng"],
    ["Tạo văn bản mới", "Mở văn bản mới có đủ các thành phần thể thức. Chỗ cần điền là “...” tô vàng."],
    ["Định dạng toàn văn bản", "Định dạng văn bản đang mở theo thể thức của cơ quan đang chọn. Không đổi chữ đậm, nghiêng đã có. Ctrl+Z để quay lại."],
    ["Làm lại tiêu đề", "Dựng lại bảng tiêu đề đầu văn bản; giữ số, ngày tháng (và trích yếu công văn) đã có."],
    ["Làm lại chữ ký", "Dựng lại khối Nơi nhận - chữ ký theo người ký, hình thức ký đang chọn; giữ các dòng nơi nhận."],
    ["Chèn phụ lục", "Thêm trang phụ lục cuối văn bản với dòng (Kèm theo ...)."],
    ["Rà lỗi", "Đánh dấu bằng nhận xét [TT]: ngoặc kép thẳng, dấu thanh kiểu cũ (uỷ, hoà), dấu cách, số ký hiệu, viết hoa, viện dẫn thiếu chữ “số”, số dưới 10, từ cảm tính, kết thúc “./.”, dấu câu nơi nhận, phông chữ."],
    ["Sửa nhanh", "Tự sửa nhóm lỗi an toàn: ngoặc kép, dấu thanh kiểu cũ, dấu cách thừa, số ký hiệu, viết hoa thường gặp."],
    ["Xóa nhận xét [TT]", "Xóa các nhận xét do Rà lỗi tạo, giữ nguyên nhận xét khác."],
], [4.2, 12.8])

h("4. Thiết đặt cho từng cơ quan")
p("Bấm “Mở thiết đặt”. File thiết đặt (ThietDat.docx) có 4 bảng; sửa xong bấm Lưu rồi “Nạp lại”.", ind=1)
items([
    "Bảng 1 – Thông số thể thức theo khối: cột DANG (HD 05-HD/VPTW), cột NN (NĐ 30/2020/NĐ-CP). Thêm khối mới bằng cách thêm cột (VD MTTQ).",
    "Bảng 2 – Cơ quan: mã, khối, dòng cấp trên (chủ quản), tên cơ quan, ký hiệu, địa danh, tên đầy đủ, tập thể lãnh đạo, chức vụ người đứng đầu, dòng lưu.",
    "Bảng 3 – Người ký: mã cơ quan, họ tên, chức vụ, hình thức ký mặc định.",
    "Bảng 4 – Loại văn bản: tên loại, viết tắt, Kính gửi/Kính trình, có tên loại hay không, dòng đầu nơi nhận, khung nội dung.",
])
p("Ví dụ thêm thôn Phìn Hồ (dùng NĐ 30):", b=True)
items([
    "Bảng 2: sao chép dòng THON-MAU, sửa Mã = PHINHO, Tên cơ quan = THÔN PHÌN HỒ, Ký hiệu = ... (theo quy định của xã), Tên đầy đủ = Thôn Phìn Hồ.",
    "Bảng 3: thêm dòng PHINHO | <họ tên trưởng thôn> | TRƯỞNG THÔN.",
    "Lưu, bấm Nạp lại, chọn cơ quan “THÔN PHÌN HỒ”.",
])
p("Ví dụ thêm chi bộ (dùng HD 05): sao chép dòng CB-MAU, sửa tên chi bộ, ký hiệu; Bảng 3 thêm bí thư, phó bí thư.", ind=1)
p("Dùng chung một file cho cả cơ quan: đặt ThietDat.docx ở thư mục dùng chung (ổ mạng, OneDrive), "
  "mỗi máy bấm “Chọn file thiết đặt” để trỏ tới file đó. Có thể gửi file qua Zalo cho thôn, chi bộ để chép vào máy.", ind=1)

h("5. Quy tắc ghép dòng chữ ký")
table([
    ["Hình thức", "Văn bản Đảng (HD 05)", "Văn bản Nhà nước (NĐ 30)"],
    ["Người đứng đầu, có tập thể", "T/M BAN THƯỜNG VỤ / BÍ THƯ", "TM. ỦY BAN NHÂN DÂN / CHỦ TỊCH"],
    ["Cấp phó, có tập thể", "T/M BAN THƯỜNG VỤ / PHÓ BÍ THƯ", "TM. ỦY BAN NHÂN DÂN / KT. CHỦ TỊCH / PHÓ CHỦ TỊCH"],
    ["Người đứng đầu, không có tập thể", "TRƯỞNG BAN", "GIÁM ĐỐC, HIỆU TRƯỞNG, TRƯỞNG THÔN"],
    ["Cấp phó, không có tập thể", "K/T TRƯỞNG BAN / PHÓ TRƯỞNG BAN", "KT. HIỆU TRƯỞNG / PHÓ HIỆU TRƯỞNG"],
    ["Thừa lệnh", "T/L BAN THƯỜNG VỤ / CHÁNH VĂN PHÒNG", "TL. CHỦ TỊCH / CHÁNH VĂN PHÒNG"],
    ["Thừa ủy quyền", "(không khai báo)", "TUQ. CHỦ TỊCH / ..."],
    ["Quyền", "Q. TRƯỞNG BAN", "Q. HIỆU TRƯỞNG"],
], [4.6, 6.0, 6.4])
p("Văn bản Đảng: dòng T/M, K/T, T/L in đậm, chức vụ bên dưới không đậm. Văn bản Nhà nước: các dòng đều đậm. "
  "Các quy tắc này nằm ở Bảng 1 (QH_..., CHUC_VU_DAM, KY_THAY_TRONG_TAP_THE, THUA_LENH_THEO), sửa được.", i=True, ind=1)

h("6. Lưu ý")
items([
    "Add-in chỉ lo thể thức; nội dung, số liệu, căn cứ, thẩm quyền do người soạn chịu trách nhiệm.",
    "Thông số mặc định đo từ văn bản mẫu thực tế; đối chiếu với HD 05-HD/VPTW và NĐ 30/2020/NĐ-CP (và văn bản sửa đổi, thay thế nếu có) rồi chỉnh Bảng 1 cho đúng.",
    "Mọi thao tác của add-in hoàn tác được bằng Ctrl+Z.",
    "Văn bản mật: thực hiện theo quy định bảo vệ bí mật nhà nước; add-in không gửi dữ liệu ra ngoài máy.",
    "Gỡ cài đặt: đóng Word, bấm đúp GoCaiDat.cmd.",
])
doc.save(sys.argv[1])
print("OK", sys.argv[1])
