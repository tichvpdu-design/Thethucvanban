# Add-in THỂ THỨC VĂN BẢN cho Microsoft Word

Add-in Word (VBA, global template `.dotm`) tự định dạng văn bản theo thể thức:
- Văn bản của Đảng, chi bộ: Hướng dẫn số 05-HD/VPTW.
- Văn bản của chính quyền, đơn vị sự nghiệp, thôn: Nghị định số 30/2020/NĐ-CP.

Mỗi cơ quan tự khai báo cơ quan, người ký, loại văn bản, thông số thể thức trong file `ThietDat.docx`.

## Cấu trúc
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
