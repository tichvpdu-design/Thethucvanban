Attribute VB_Name = "modTTRibbon"
' Add-in THE THUC VAN BAN - callback cua the THE THUC VB tren thanh Ribbon
Option Explicit

Public gRibbon As IRibbonUI

Public Sub TT_OnLoad(ribbon As IRibbonUI)
    Set gRibbon = ribbon
    ' Khong doc thiet dat trong callback cua Ribbon (Word co the bi treo).
    ' Hen 2 giay sau khi Word khoi dong xong moi doc.
    On Error Resume Next
    Application.OnTime When:=Now + TimeSerial(0, 0, 2), Name:="TheThucVB.modTTRibbon.TT_DeferredLoad"
End Sub

Public Sub TT_DeferredLoad()
    On Error Resume Next
    If Not gLoaded Then LoadSettings True
    RefreshRibbon
End Sub

Public Sub RefreshRibbon()
    On Error Resume Next
    If Not gRibbon Is Nothing Then gRibbon.Invalidate
End Sub

Private Function NotReadyLabel() As String
    NotReadyLabel = "(chưa nạp thiết đặt - bấm Nạp lại)"
End Function

Private Function HTLabel(ByVal i As Long) As String
    Select Case i
        Case 0: HTLabel = "Tự động (theo chức vụ)"
        Case 1: HTLabel = "Ký trực tiếp / phụ trách"
        Case 2: HTLabel = "Thay mặt tập thể (T/M, TM.)"
        Case 3: HTLabel = "Ký thay (K/T, KT.)"
        Case 4: HTLabel = "Thay mặt + ký thay (TM. KT.)"
        Case 5: HTLabel = "Thừa lệnh (T/L, TL.)"
        Case 6: HTLabel = "Thừa ủy quyền (TUQ.)"
        Case 7: HTLabel = "Quyền (Q.)"
    End Select
End Function

Private Function PosOf(c As Collection, ByVal v As Long) As Long
    Dim i As Long
    For i = 1 To c.Count
        If c(i) = v Then
            PosOf = i - 1
            Exit Function
        End If
    Next
    PosOf = 0
End Function

Public Sub TT_GetCount(control As IRibbonControl, ByRef returnedVal)
    On Error Resume Next
    returnedVal = 0
    If Not gLoaded Then
        If control.ID = "ddHT" Then returnedVal = 8 Else returnedVal = 1
        Exit Sub
    End If
    Select Case control.ID
        Case "ddCQ"
            If Not gCQ Is Nothing Then returnedVal = gCQ.Count
        Case "ddLoai"
            returnedVal = LoaiIdx().Count
        Case "ddNK"
            returnedVal = NKIdx().Count
        Case "ddHT"
            returnedVal = 8
    End Select
End Sub

Public Sub TT_GetLabel(control As IRibbonControl, index As Integer, ByRef returnedVal)
    On Error Resume Next
    Dim c As Collection, d As Object
    returnedVal = ""
    If Not gLoaded And control.ID <> "ddHT" Then
        returnedVal = NotReadyLabel()
        Exit Sub
    End If
    Select Case control.ID
        Case "ddCQ"
            Set d = gCQ(index + 1)
            returnedVal = JoinLines(DV(d, "TEN")) & " [" & DV(d, "MA") & "]"
        Case "ddLoai"
            Set c = LoaiIdx()
            returnedVal = DV(gLoai(c(index + 1)), "TEN")
        Case "ddNK"
            Set c = NKIdx()
            Set d = gNK(c(index + 1))
            returnedVal = DV(d, "HO_TEN") & " - " & JoinLines(DV(d, "CHUC_VU"))
        Case "ddHT"
            returnedVal = HTLabel(index)
    End Select
End Sub

Public Sub TT_GetSel(control As IRibbonControl, ByRef returnedVal)
    On Error Resume Next
    returnedVal = 0
    If Not gLoaded Then
        If control.ID = "ddHT" Then returnedVal = gSelHT
        Exit Sub
    End If
    Select Case control.ID
        Case "ddCQ"
            If gSelCQ > 0 Then returnedVal = gSelCQ - 1
        Case "ddLoai"
            returnedVal = PosOf(LoaiIdx(), gSelLoai)
        Case "ddNK"
            returnedVal = PosOf(NKIdx(), gSelNK)
        Case "ddHT"
            returnedVal = gSelHT
    End Select
End Sub

Public Sub TT_DDChange(control As IRibbonControl, id As String, index As Integer)
    On Error Resume Next
    Dim c As Collection, oldLoai As String
    If Not gLoaded And control.ID <> "ddHT" Then Exit Sub
    Select Case control.ID
        Case "ddCQ"
            oldLoai = DV(CurLoai(), "TEN")
            gSelCQ = index + 1
            FixLoaiNK oldLoai, ""
            RefreshRibbon
        Case "ddLoai"
            Set c = LoaiIdx()
            gSelLoai = c(index + 1)
        Case "ddNK"
            Set c = NKIdx()
            gSelNK = c(index + 1)
        Case "ddHT"
            gSelHT = index
    End Select
    SaveSel
End Sub

Public Sub TT_Click(control As IRibbonControl)
    Select Case control.ID
        Case "btnMoi": TaoVanBanMoi
        Case "btnDinhDang": DinhDangToanVanBan
        Case "btnTieuDe": LamLaiTieuDe
        Case "btnChuKy": LamLaiChuKy
        Case "btnPhuLuc": ChenPhuLuc
        Case "btnRaLoi": RaLoi
        Case "btnSuaNhanh": SuaNhanh
        Case "btnXoaNX": XoaNhanXetTT
        Case "btnMoTD": MoThietDat
        Case "btnNapLai": NapLaiThietDat
        Case "btnChonFile": ChonFileThietDat
        Case "btnHuongDan": HuongDan
    End Select
End Sub

' ================= Thiet dat =================
Public Sub MoThietDat()
    Dim p As String
    On Error GoTo EH
    p = SettingsPath()
    If Not CreateObject("Scripting.FileSystemObject").FileExists(p) Then
        Msg "Không tìm thấy file thiết đặt:" & vbCr & p, 48
        Exit Sub
    End If
    Application.Documents.Open FileName:=p, ReadOnly:=False, AddToRecentFiles:=False, Visible:=True
    Msg "Sửa các bảng trong file thiết đặt, bấm Lưu (Ctrl+S), rồi bấm “Nạp lại” trên thẻ THỂ THỨC VB." & vbCr & vbCr & _
        "Không đổi thứ tự 4 bảng và thứ tự các cột. Muốn tạm bỏ một dòng: gõ dấu # ở đầu ô thứ nhất.", 64
    Exit Sub
EH:
    Msg "Không mở được file thiết đặt: " & Err.Description, 16
End Sub

Public Sub NapLaiThietDat()
    gLoaded = False
    If LoadSettings(False) Then
        RefreshRibbon
        Msg "Đã nạp thiết đặt:" & vbCr & _
            "- " & gProf.Count & " khối thể thức;" & vbCr & _
            "- " & gCQ.Count & " cơ quan;" & vbCr & _
            "- " & gNK.Count & " người ký;" & vbCr & _
            "- " & gLoai.Count & " loại văn bản." & vbCr & vbCr & _
            "File: " & SettingsPath(), 64
    End If
End Sub

Public Sub ChonFileThietDat()
    Dim fd As Object
    On Error GoTo EH
    Set fd = Application.FileDialog(3)
    fd.AllowMultiSelect = False
    fd.Title = "Chọn file thiết đặt (ThietDat.docx)"
    fd.Filters.Clear
    fd.Filters.Add "Word", "*.docx;*.doc"
    If fd.Show = -1 Then
        SaveSetting APP_KEY, "CauHinh", "File", HexEnc(fd.SelectedItems(1))
        NapLaiThietDat
    End If
    Exit Sub
EH:
    Msg "Lỗi: " & Err.Description, 16
End Sub

Public Sub HuongDan()
    Dim p As String
    On Error GoTo EH
    p = SettingsFolder() & "\HuongDan.docx"
    If CreateObject("Scripting.FileSystemObject").FileExists(p) Then
        Application.Documents.Open FileName:=p, ReadOnly:=True, AddToRecentFiles:=False
    Else
        Msg "Không tìm thấy file hướng dẫn: " & p, 48
    End If
    Exit Sub
EH:
    Msg "Lỗi: " & Err.Description, 16
End Sub
