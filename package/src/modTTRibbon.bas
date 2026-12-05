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
    NotReadyLabel = U("(ch`01B0a n`1EA1p thi`1EBFt `0111`1EB7t - b`1EA5m N`1EA1p l`1EA1i)")
End Function

Private Function HTLabel(ByVal i As Long) As String
    Select Case i
        Case 0: HTLabel = U("T`1EF1 `0111`1ED9ng (theo ch`1EE9c v`1EE5)")
        Case 1: HTLabel = U("K`00FD tr`1EF1c ti`1EBFp / ph`1EE5 tr`00E1ch")
        Case 2: HTLabel = U("Thay m`1EB7t t`1EADp th`1EC3 (T/M, TM.)")
        Case 3: HTLabel = U("K`00FD thay (K/T, KT.)")
        Case 4: HTLabel = U("Thay m`1EB7t + k`00FD thay (TM. KT.)")
        Case 5: HTLabel = U("Th`1EEBa l`1EC7nh (T/L, TL.)")
        Case 6: HTLabel = U("Th`1EEBa `1EE7y quy`1EC1n (TUQ.)")
        Case 7: HTLabel = U("Quy`1EC1n (Q.)")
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
        Msg U("Kh`00F4ng t`00ECm th`1EA5y file thi`1EBFt `0111`1EB7t:") & vbCr & p, 48
        Exit Sub
    End If
    Application.Documents.Open FileName:=p, ReadOnly:=False, AddToRecentFiles:=False, Visible:=True
    Msg U("S`1EEDa c`00E1c b`1EA3ng trong file thi`1EBFt `0111`1EB7t, b`1EA5m L`01B0u (Ctrl+S), r`1ED3i b`1EA5m `201CN`1EA1p l`1EA1i`201D tr`00EAn th`1EBB TH`1EC2 TH`1EE8C VB.") & vbCr & vbCr & _
        U("Kh`00F4ng `0111`1ED5i th`1EE9 t`1EF1 4 b`1EA3ng v`00E0 th`1EE9 t`1EF1 c`00E1c c`1ED9t. Mu`1ED1n t`1EA1m b`1ECF m`1ED9t d`00F2ng: g`00F5 d`1EA5u # `1EDF `0111`1EA7u `00F4 th`1EE9 nh`1EA5t."), 64
    Exit Sub
EH:
    Msg U("Kh`00F4ng m`1EDF `0111`01B0`1EE3c file thi`1EBFt `0111`1EB7t: ") & Err.Description, 16
End Sub

Public Sub NapLaiThietDat()
    gLoaded = False
    If LoadSettings(False) Then
        RefreshRibbon
        Msg U("`0110`00E3 n`1EA1p thi`1EBFt `0111`1EB7t:") & vbCr & _
            "- " & gProf.Count & U(" kh`1ED1i th`1EC3 th`1EE9c;") & vbCr & _
            "- " & gCQ.Count & U(" c`01A1 quan;") & vbCr & _
            "- " & gNK.Count & U(" ng`01B0`1EDDi k`00FD;") & vbCr & _
            "- " & gLoai.Count & U(" lo`1EA1i v`0103n b`1EA3n.") & vbCr & vbCr & _
            "File: " & SettingsPath(), 64
    End If
End Sub

Public Sub ChonFileThietDat()
    Dim fd As Object
    On Error GoTo EH
    Set fd = Application.FileDialog(3)
    fd.AllowMultiSelect = False
    fd.Title = U("Ch`1ECDn file thi`1EBFt `0111`1EB7t (ThietDat.docx)")
    fd.Filters.Clear
    fd.Filters.Add "Word", "*.docx;*.doc"
    If fd.Show = -1 Then
        SaveSetting APP_KEY, "CauHinh", "File", HexEnc(fd.SelectedItems(1))
        NapLaiThietDat
    End If
    Exit Sub
EH:
    Msg U("L`1ED7i: ") & Err.Description, 16
End Sub

Public Sub HuongDan()
    Dim p As String
    On Error GoTo EH
    p = SettingsFolder() & "\HuongDan.docx"
    If CreateObject("Scripting.FileSystemObject").FileExists(p) Then
        Application.Documents.Open FileName:=p, ReadOnly:=True, AddToRecentFiles:=False
    Else
        Msg U("Kh`00F4ng t`00ECm th`1EA5y file h`01B0`1EDBng d`1EABn: ") & p, 48
    End If
    Exit Sub
EH:
    Msg U("L`1ED7i: ") & Err.Description, 16
End Sub
