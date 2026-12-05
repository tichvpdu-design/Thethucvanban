# Add-in THỂ THỨC VĂN BẢN cho Microsoft Word

Add-in Word (VBA, global template `.dotm`) tự định dạng văn bản theo thể thức:
- Văn bản của Đảng, chi bộ: Hướng dẫn số 05-HD/VPTW.
- Văn bản của chính quyền, đơn vị sự nghiệp, thôn: Nghị định số 30/2020/NĐ-CP.

Mỗi cơ quan tự khai báo cơ quan, người ký, loại văn bản, thông số thể thức trong file `ThietDat.docx`.

## Phần mềm chạy độc lập (không cần add-in)
Thư mục `app/`: phần mềm Python (giao diện CustomTkinter, thư viện python-docx), làm việc trực tiếp trên file .docx, không cần macro.
- Tải bản dựng sẵn: mục **Releases** > `app-latest` > `TheThucVB_Setup.exe` (bộ cài: tạo lối tắt Start menu và Desktop, gỡ trong Settings > Apps). Bản chạy liền không cần cài: `TheThucVB.exe`.
- Chức năng: soạn văn bản mới đúng thể thức; **Xử lý văn bản** (gộp định dạng và sửa lỗi, mỗi nhóm lỗi một ô tích; file mới đuôi `_TT`; sửa theo quy ước chữ sai đỏ gạch ngang, chữ sửa xanh, kèm nhận xét [TT]); thiết đặt cơ quan, người ký, loại văn bản, thông số.
- Chạy từ mã nguồn: `pip install python-docx pillow customtkinter` rồi `python app/main.py`.
- Bản .exe được GitHub Actions dựng trên Windows (`.github/workflows/build-app.yml`) mỗi khi `app/` thay đổi.

## Cấu trúc add-in Word
- `package/` – bộ cài cho người dùng: `CaiDat.cmd`, `GoCaiDat.cmd`, `src/*.bas` (mã đã chuyển ASCII), `customUI14.xml`, `ThietDat.docx`, `HuongDan.docx`.
- `_build/vba/` – mã VBA gốc (UTF-8, có tiếng Việt).
- `_build/build_vba.py` – chuyển mã gốc sang `.bas` ASCII và kiểm tra khối lệnh: `python3 _build/build_vba.py package/src`.
- `_build/build_thietdat.py`, `_build/build_huongdan.py` – tạo `ThietDat.docx`, `HuongDan.docx`.

## Cài đặt
- Cách 1 (khuyên dùng): tải `dist/TheThucVB_Setup.exe`, đóng Word, bấm đúp và làm theo hướng dẫn. Không cần quyền quản trị; gỡ trong Settings > Apps hoặc Start menu > Thể thức văn bản > Gỡ cài đặt.
- Cách 2: giải nén thư mục `package`, đóng Word, bấm đúp `package/CaiDat.cmd`.

Xem `HuongDan.docx`.

## Tạo lại bộ cài
`makensis -DSRC=package -DOUT=dist/TheThucVB_Setup.exe _build/installer/TheThucVB.nsi` (NSIS 3).

Phiên bản 1 – chưa kiểm thử đầy đủ trên Word.
