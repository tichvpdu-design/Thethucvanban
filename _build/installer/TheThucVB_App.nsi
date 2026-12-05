; Bo cai dat PHAN MEM DOC LAP The thuc van ban (Windows, khong can quyen quan tri)
; Bien dich: makensis -DEXE=<TheThucVB.exe> -DICO=<icon.ico> -DOUT=<file setup> TheThucVB_App.nsi
Unicode true
ManifestDPIAware true
RequestExecutionLevel user
SetCompressor /SOLID lzma

!include "MUI2.nsh"
!include "LogicLib.nsh"

!ifndef VERSION
  !define VERSION "2.0.0"
!endif
!define APPNAME "Thể thức văn bản"
!define APPKEY "TheThucVB_App"
!define UNINSTKEY "Software\Microsoft\Windows\CurrentVersion\Uninstall\${APPKEY}"

Name "${APPNAME}"
OutFile "${OUT}"
Icon "${ICO}"
UninstallIcon "${ICO}"
InstallDir "$LOCALAPPDATA\Programs\${APPKEY}"
InstallDirRegKey HKCU "Software\${APPKEY}" "InstallDir"
BrandingText "Thể thức văn bản ${VERSION}"
ShowInstDetails show

VIProductVersion "${VERSION}.0"
VIAddVersionKey /LANG=1066 "ProductName" "Thể thức văn bản"
VIAddVersionKey /LANG=1066 "FileDescription" "Cài đặt phần mềm Thể thức văn bản"
VIAddVersionKey /LANG=1066 "FileVersion" "${VERSION}"
VIAddVersionKey /LANG=1066 "ProductVersion" "${VERSION}"
VIAddVersionKey /LANG=1066 "LegalCopyright" "Sử dụng nội bộ"

!define MUI_ICON "${ICO}"
!define MUI_UNICON "${ICO}"
!define MUI_ABORTWARNING
!define MUI_WELCOMEPAGE_TITLE "Cài đặt phần mềm Thể thức văn bản"
!define MUI_WELCOMEPAGE_TEXT "Phần mềm soạn mới, định dạng và rà soát lỗi văn bản theo Hướng dẫn số 05-HD/VPTW (văn bản Đảng) và Nghị định số 30/2020/NĐ-CP (văn bản nhà nước). Chạy độc lập, không cần mở Word.$\r$\n$\r$\nChương trình sẽ tạo lối tắt trong Start menu và trên màn hình Desktop. Không cần quyền quản trị.$\r$\n$\r$\nBấm Tiếp để cài đặt."
!define MUI_FINISHPAGE_TITLE "Cài đặt xong"
!define MUI_FINISHPAGE_TEXT "Mở phần mềm bằng biểu tượng “Thể thức văn bản” trên màn hình Desktop hoặc trong Start menu.$\r$\n$\r$\nThiết đặt cũ (cơ quan, người ký...) được giữ nguyên."
!define MUI_FINISHPAGE_RUN "$INSTDIR\TheThucVB.exe"
!define MUI_FINISHPAGE_RUN_TEXT "Mở phần mềm ngay"

!insertmacro MUI_PAGE_WELCOME
!insertmacro MUI_PAGE_INSTFILES
!insertmacro MUI_PAGE_FINISH
!insertmacro MUI_UNPAGE_CONFIRM
!insertmacro MUI_UNPAGE_INSTFILES
!insertmacro MUI_LANGUAGE "Vietnamese"

Section "Cai dat" SecMain
  ; Dong phan mem neu dang mo de ghi de duoc
  nsExec::Exec '"$SYSDIR\taskkill.exe" /F /IM TheThucVB.exe'
  Pop $0
  Sleep 800
  SetOutPath "$INSTDIR"
  SetOverwrite on
  File "/oname=TheThucVB.exe" "${EXE}"
  File "/oname=icon.ico" "${ICO}"
  WriteUninstaller "$INSTDIR\GoCaiDat.exe"

  ; Loi tat: Start menu + Desktop
  SetShellVarContext current
  CreateShortCut "$SMPROGRAMS\${APPNAME}.lnk" "$INSTDIR\TheThucVB.exe" "" "$INSTDIR\icon.ico" 0 SW_SHOWNORMAL "" "Soạn và định dạng văn bản theo thể thức"
  CreateShortCut "$DESKTOP\${APPNAME}.lnk" "$INSTDIR\TheThucVB.exe" "" "$INSTDIR\icon.ico" 0 SW_SHOWNORMAL "" "Soạn và định dạng văn bản theo thể thức"

  ; Dang ky go cai dat trong Settings > Apps
  WriteRegStr HKCU "Software\${APPKEY}" "InstallDir" "$INSTDIR"
  WriteRegStr HKCU "${UNINSTKEY}" "DisplayName" "${APPNAME}"
  WriteRegStr HKCU "${UNINSTKEY}" "DisplayVersion" "${VERSION}"
  WriteRegStr HKCU "${UNINSTKEY}" "Publisher" "Thể thức văn bản"
  WriteRegStr HKCU "${UNINSTKEY}" "DisplayIcon" "$INSTDIR\icon.ico"
  WriteRegStr HKCU "${UNINSTKEY}" "InstallLocation" "$INSTDIR"
  WriteRegStr HKCU "${UNINSTKEY}" "UninstallString" '"$INSTDIR\GoCaiDat.exe"'
  WriteRegStr HKCU "${UNINSTKEY}" "QuietUninstallString" '"$INSTDIR\GoCaiDat.exe" /S'
  WriteRegDWORD HKCU "${UNINSTKEY}" "NoModify" 1
  WriteRegDWORD HKCU "${UNINSTKEY}" "NoRepair" 1
  WriteRegDWORD HKCU "${UNINSTKEY}" "EstimatedSize" 40000

  ; Lam moi bieu tuong tren Desktop
  System::Call 'shell32::SHChangeNotify(i 0x08000000, i 0, p 0, p 0)'
SectionEnd

Section "Uninstall"
  nsExec::Exec '"$SYSDIR\taskkill.exe" /F /IM TheThucVB.exe'
  Pop $0
  Sleep 800
  SetShellVarContext current
  Delete "$SMPROGRAMS\${APPNAME}.lnk"
  Delete "$DESKTOP\${APPNAME}.lnk"
  Delete "$INSTDIR\TheThucVB.exe"
  Delete "$INSTDIR\icon.ico"
  Delete "$INSTDIR\GoCaiDat.exe"
  RMDir "$INSTDIR"
  DeleteRegKey HKCU "${UNINSTKEY}"
  DeleteRegKey HKCU "Software\${APPKEY}"
  ; Thiet dat trong %APPDATA%\TheThucVB duoc giu lai
  System::Call 'shell32::SHChangeNotify(i 0x08000000, i 0, p 0, p 0)'
SectionEnd
