; Bo cai dat Add-in THE THUC VAN BAN cho Microsoft Word (Windows)
; Bien dich: makensis -DSRC=<thu muc package> -DOUT=<file exe> TheThucVB.nsi
Unicode true
ManifestDPIAware true
RequestExecutionLevel user
SetCompressor /SOLID lzma

!include "MUI2.nsh"
!include "x64.nsh"
!include "LogicLib.nsh"

!ifndef SRC
  !define SRC "..\..\package"
!endif
!ifndef OUT
  !define OUT "TheThucVB_Setup.exe"
!endif
!define APPNAME "Thể thức văn bản"
!define APPKEY "TheThucVB"
!define VERSION "1.0.0"
!define UNINSTKEY "Software\Microsoft\Windows\CurrentVersion\Uninstall\${APPKEY}"
!define PS '"$WINDIR\System32\WindowsPowerShell\v1.0\powershell.exe" -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden'

Name "${APPNAME} - Add-in cho Word"
OutFile "${OUT}"
InstallDir "$LOCALAPPDATA\Programs\${APPKEY}"
InstallDirRegKey HKCU "Software\${APPKEY}" "InstallDir"
BrandingText "Add-in Thể thức văn bản ${VERSION}"
ShowInstDetails show
ShowUninstDetails show

VIProductVersion "1.0.0.0"
VIAddVersionKey /LANG=1066 "ProductName" "Add-in Thể thức văn bản"
VIAddVersionKey /LANG=1066 "FileDescription" "Cài đặt Add-in Thể thức văn bản cho Microsoft Word"
VIAddVersionKey /LANG=1066 "FileVersion" "${VERSION}"
VIAddVersionKey /LANG=1066 "ProductVersion" "${VERSION}"
VIAddVersionKey /LANG=1066 "LegalCopyright" "Sử dụng nội bộ"

!define MUI_ABORTWARNING
!define MUI_WELCOMEPAGE_TITLE "Cài đặt Add-in Thể thức văn bản"
!define MUI_WELCOMEPAGE_TEXT "Chương trình sẽ cài thẻ THỂ THỨC VB vào Microsoft Word (Office 365, 2016 trở lên) để soạn và định dạng văn bản theo Hướng dẫn số 05-HD/VPTW (văn bản Đảng) và Nghị định số 30/2020/NĐ-CP (văn bản chính quyền, đơn vị sự nghiệp, thôn).$\r$\n$\r$\nTrước khi tiếp tục, hãy LƯU và ĐÓNG tất cả cửa sổ Word.$\r$\n$\r$\nBấm Tiếp để cài đặt."
!define MUI_FINISHPAGE_TITLE "Cài đặt xong"
!define MUI_FINISHPAGE_TEXT "Mở Word, trên thanh công cụ sẽ có thẻ THỂ THỨC VB.$\r$\n$\r$\nLối tắt Hướng dẫn, Thiết đặt và Gỡ cài đặt nằm trong Start menu, mục “Thể thức văn bản”."
!define MUI_FINISHPAGE_RUN
!define MUI_FINISHPAGE_RUN_TEXT "Mở tài liệu hướng dẫn"
!define MUI_FINISHPAGE_RUN_FUNCTION OpenGuide

!insertmacro MUI_PAGE_WELCOME
!insertmacro MUI_PAGE_INSTFILES
!insertmacro MUI_PAGE_FINISH
!insertmacro MUI_UNPAGE_CONFIRM
!insertmacro MUI_UNPAGE_INSTFILES
!insertmacro MUI_LANGUAGE "Vietnamese"

; ---------- Cho Word dong (chi tinh cua so Word dang hien) ----------
Function un.WaitWordClosed
  loop:
    FindWindow $0 "OpusApp"
    ${If} $0 <> 0
      System::Call 'user32::IsWindowVisible(p r0) i .r1'
      ${If} $1 <> 0
        MessageBox MB_RETRYCANCEL|MB_ICONEXCLAMATION "Word đang mở.$\r$\n$\r$\nHãy LƯU và ĐÓNG tất cả cửa sổ Word, rồi bấm Retry (Thử lại)." IDRETRY loop
        Abort "Đã hủy vì Word đang mở."
      ${EndIf}
    ${EndIf}
FunctionEnd

Function OpenGuide
  ${If} ${FileExists} "$APPDATA\${APPKEY}\HuongDan.docx"
    ExecShell "open" "$APPDATA\${APPKEY}\HuongDan.docx"
  ${Else}
    ExecShell "open" "$INSTDIR\HuongDan.docx"
  ${EndIf}
FunctionEnd

Section "Cài đặt" SecMain
  SectionIn RO
  SetShellVarContext current
  ${DisableX64FSRedirection}

  DetailPrint "Chép các tệp chương trình..."
  SetOutPath "$INSTDIR"
  File "${SRC}\CaiDat.ps1"
  File "${SRC}\GoCaiDat.ps1"
  File "${SRC}\customUI14.xml"
  File "${SRC}\ThietDat.docx"
  File "${SRC}\HuongDan.docx"
  SetOutPath "$INSTDIR\src"
  File "${SRC}\src\*.bas"
  SetOutPath "$INSTDIR"

  retry:
  DetailPrint "Tạo add-in trong Word và gắn thẻ THỂ THỨC VB (10 - 60 giây; Word sẽ hiện lên, không gõ gì vào Word; nếu Word hiện hộp thoại thì xử lý hoặc chụp màn hình)..."
  nsExec::Exec /TIMEOUT=360000 '${PS} -File "$INSTDIR\CaiDat.ps1" -Silent -LogFile "$INSTDIR\CaiDat.log"'
  Pop $0
  DetailPrint "Kết quả: $0"
  ; Kiem tra ket qua thuc te: add-in da nam trong thu muc khoi dong cua Word chua
  ${If} $0 != "0"
  ${AndIf} $0 != "2"
    ReadRegStr $2 HKCU "Software\${APPKEY}" "StartupPath"
    ${If} $2 == ""
      StrCpy $2 "$APPDATA\Microsoft\Word\STARTUP"
    ${EndIf}
    ${If} ${FileExists} "$2\TheThucVB.dotm"
    ${AndIf} ${FileExists} "$APPDATA\${APPKEY}\HuongDan.docx"
      DetailPrint "Add-in đã có trong $2 - coi như cài xong."
      StrCpy $0 "0"
    ${EndIf}
  ${EndIf}
  ${If} $0 == "2"
    MessageBox MB_RETRYCANCEL|MB_ICONEXCLAMATION "Word đang mở.$\r$\n$\r$\nHãy LƯU và ĐÓNG tất cả cửa sổ Word, rồi bấm Retry (Thử lại)." IDRETRY retry
    Abort "Đã hủy vì Word đang mở."
  ${ElseIf} $0 != "0"
    MessageBox MB_YESNO|MB_ICONSTOP "Cài add-in vào Word không thành công (mã lỗi $0).$\r$\n$\r$\nMở nhật ký cài đặt để xem nguyên nhân và cách xử lý?" IDNO +2
      ExecShell "open" "notepad.exe" '"$INSTDIR\CaiDat.log"'
    Abort "Cài đặt không thành công."
  ${EndIf}
  DetailPrint "Đã cài add-in vào Word."

  DetailPrint "Tạo lối tắt trong Start menu..."
  CreateDirectory "$SMPROGRAMS\${APPNAME}"
  CreateShortcut "$SMPROGRAMS\${APPNAME}\Hướng dẫn sử dụng.lnk" "$APPDATA\${APPKEY}\HuongDan.docx"
  CreateShortcut "$SMPROGRAMS\${APPNAME}\Thiết đặt cơ quan, người ký.lnk" "$APPDATA\${APPKEY}\ThietDat.docx"
  CreateShortcut "$SMPROGRAMS\${APPNAME}\Thư mục thiết đặt.lnk" "$APPDATA\${APPKEY}"
  CreateShortcut "$SMPROGRAMS\${APPNAME}\Gỡ cài đặt.lnk" "$INSTDIR\GoCaiDat.exe"

  WriteUninstaller "$INSTDIR\GoCaiDat.exe"
  WriteRegStr HKCU "Software\${APPKEY}" "InstallDir" "$INSTDIR"
  WriteRegStr HKCU "${UNINSTKEY}" "DisplayName" "Add-in Thể thức văn bản cho Word"
  WriteRegStr HKCU "${UNINSTKEY}" "DisplayVersion" "${VERSION}"
  WriteRegStr HKCU "${UNINSTKEY}" "Publisher" "TheThucVB"
  WriteRegStr HKCU "${UNINSTKEY}" "InstallLocation" "$INSTDIR"
  WriteRegStr HKCU "${UNINSTKEY}" "UninstallString" '"$INSTDIR\GoCaiDat.exe"'
  WriteRegDWORD HKCU "${UNINSTKEY}" "NoModify" 1
  WriteRegDWORD HKCU "${UNINSTKEY}" "NoRepair" 1
  ${EnableX64FSRedirection}
SectionEnd

Section "Uninstall"
  Call un.WaitWordClosed
  SetShellVarContext current
  ${DisableX64FSRedirection}
  StrCpy $1 ""
  MessageBox MB_YESNO|MB_ICONQUESTION|MB_DEFBUTTON2 "Xóa luôn file thiết đặt (cơ quan, người ký đã khai báo) trong thư mục$\r$\n$APPDATA\${APPKEY} ?$\r$\n$\r$\nChọn No (Không) để giữ lại, lần sau cài lại vẫn dùng được." IDNO +2
    StrCpy $1 "-XoaThietDat"

  DetailPrint "Gỡ add-in khỏi Word..."
  nsExec::Exec '${PS} -File "$INSTDIR\GoCaiDat.ps1" -Silent $1'
  Pop $0

  Delete "$SMPROGRAMS\${APPNAME}\*.lnk"
  RMDir "$SMPROGRAMS\${APPNAME}"
  Delete "$INSTDIR\src\*.bas"
  RMDir "$INSTDIR\src"
  Delete "$INSTDIR\CaiDat.ps1"
  Delete "$INSTDIR\GoCaiDat.ps1"
  Delete "$INSTDIR\customUI14.xml"
  Delete "$INSTDIR\ThietDat.docx"
  Delete "$INSTDIR\HuongDan.docx"
  Delete "$INSTDIR\CaiDat.log"
  Delete "$INSTDIR\GoCaiDat.exe"
  RMDir "$INSTDIR"
  DeleteRegKey HKCU "${UNINSTKEY}"
  DeleteRegKey HKCU "Software\${APPKEY}"
  ${EnableX64FSRedirection}
SectionEnd
