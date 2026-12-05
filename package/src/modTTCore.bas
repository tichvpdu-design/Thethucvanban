Attribute VB_Name = "modTTCore"
' Add-in THE THUC VAN BAN - module loi: doc thiet dat, trang thai lua chon
' Chuoi tieng Viet trong file nay duoc build.py doi sang U("...") de VBA doc duoc
Option Explicit

Private Declare PtrSafe Function MessageBoxW Lib "user32" (ByVal hWnd As LongPtr, ByVal lpText As LongPtr, ByVal lpCaption As LongPtr, ByVal uType As Long) As Long

Public Const APP_KEY As String = "TheThucVB"

Public gProf As Object
Public gCQ As Collection
Public gNK As Collection
Public gLoai As Collection
Public gLoaded As Boolean
Public gSelCQ As Long
Public gSelLoai As Long
Public gSelNK As Long
Public gSelHT As Long

' ================= Tien ich chuoi Unicode =================
Public Function U(ByVal s As String) As String
    Dim i As Long, n As Long, out As String, c As String
    n = Len(s)
    i = 1
    Do While i <= n
        c = Mid$(s, i, 1)
        If c = "`" And i + 4 <= n Then
            out = out & ChrW$(CLng("&H" & Mid$(s, i + 1, 4)))
            i = i + 5
        Else
            out = out & c
            i = i + 1
        End If
    Loop
    U = out
End Function

Public Function AppTitle() As String
    AppTitle = U("Th`1EC3 th`1EE9c v`0103n b`1EA3n")
End Function

Public Function Msg(ByVal text As String, Optional ByVal flags As Long = 64) As Long
    Dim cap As String
    cap = AppTitle()
    Msg = MessageBoxW(0, StrPtr(text), StrPtr(cap), flags Or &H40000)
End Function

Public Function HexEnc(ByVal s As String) As String
    Dim i As Long, out As String
    For i = 1 To Len(s)
        out = out & Right$("0000" & Hex$(AscW(Mid$(s, i, 1)) And &HFFFF&), 4)
    Next
    HexEnc = out
End Function

Public Function HexDec(ByVal s As String) As String
    Dim i As Long, out As String
    On Error GoTo EH
    For i = 1 To Len(s) - 3 Step 4
        out = out & ChrW$(CLng("&H" & Mid$(s, i, 4)))
    Next
EH:
    HexDec = out
End Function

Public Function NewDict() As Object
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    d.CompareMode = 1
    Set NewDict = d
End Function

Public Function DV(d As Object, ByVal k As String) As String
    If d Is Nothing Then Exit Function
    If d.Exists(k) Then DV = CStr(d(k))
End Function

Public Function CleanTxt(ByVal s As String) As String
    s = Replace(s, Chr(7), "")
    s = Replace(s, Chr(11), vbCr)
    s = Replace(s, ChrW(160), " ")
    s = Replace(s, vbLf, "")
    Do While Len(s) > 0
        If Right$(s, 1) = vbCr Or Right$(s, 1) = " " Or Right$(s, 1) = vbTab Then
            s = Left$(s, Len(s) - 1)
        Else
            Exit Do
        End If
    Loop
    Do While Len(s) > 0
        If Left$(s, 1) = vbCr Or Left$(s, 1) = " " Or Left$(s, 1) = vbTab Then
            s = Mid$(s, 2)
        Else
            Exit Do
        End If
    Loop
    CleanTxt = s
End Function

Public Function SplitLines(ByVal s As String) As Collection
    Dim c As New Collection, a() As String, i As Long, x As String
    If Len(s) > 0 Then
        a = Split(s, vbCr)
        For i = LBound(a) To UBound(a)
            x = CleanTxt(a(i))
            If Len(x) > 0 Then c.Add x
        Next
    End If
    Set SplitLines = c
End Function

Public Function JoinLines(ByVal s As String) As String
    Dim c As Collection, i As Long, out As String
    Set c = SplitLines(s)
    For i = 1 To c.Count
        If i > 1 Then out = out & " "
        out = out & c(i)
    Next
    JoinLines = out
End Function

Public Function CellT(t As Table, ByVal r As Long, ByVal c As Long) As String
    On Error GoTo EH
    CellT = CleanTxt(t.Cell(r, c).Range.Text)
    Exit Function
EH:
    CellT = ""
End Function

Public Function Num(ByVal s As String, ByVal dflt As Double) As Double
    s = LCase$(Trim$(s))
    s = Replace(s, "pt", "")
    s = Replace(s, "cm", "")
    s = Replace(s, "mm", "")
    s = Trim$(Replace(s, ",", "."))
    If Len(s) = 0 Then
        Num = dflt
    ElseIf s Like "*[0-9]*" Then
        Num = Val(s)
    Else
        Num = dflt
    End If
End Function

Public Function IsYes(ByVal s As String) As Boolean
    s = UCase$(Trim$(s))
    If Len(s) = 0 Then Exit Function
    Select Case Left$(s, 1)
        Case "C", "Y", "X", "1", "T"
            IsYes = True
    End Select
End Function

Public Function InKhoi(ByVal field As String, ByVal code As String) As Boolean
    Dim a() As String, i As Long
    If Len(code) = 0 Then Exit Function
    a = Split(Replace(field, ";", ","), ",")
    For i = LBound(a) To UBound(a)
        If StrComp(Trim$(a(i)), code, vbTextCompare) = 0 Then InKhoi = True: Exit Function
    Next
End Function

' ================= Duong dan thiet dat =================
Public Function DefaultSettingsPath() As String
    Dim p As String
    On Error Resume Next
    p = CreateObject("WScript.Shell").ExpandEnvironmentStrings("%APPDATA%")
    If Len(p) = 0 Then p = Environ$("APPDATA")
    DefaultSettingsPath = p & "\TheThucVB\ThietDat.docx"
End Function

Public Function SettingsPath() As String
    Dim p As String
    p = GetSetting(APP_KEY, "CauHinh", "File", "")
    If Len(p) > 0 Then p = HexDec(p)
    If Len(p) = 0 Then p = DefaultSettingsPath()
    SettingsPath = p
End Function

Public Function SettingsFolder() As String
    Dim p As String, k As Long
    p = SettingsPath()
    k = InStrRev(p, "\")
    If k > 0 Then SettingsFolder = Left$(p, k - 1)
End Function

' ================= Doc file thiet dat =================
Public Function LoadSettings(Optional ByVal silent As Boolean = False) As Boolean
    Static busy As Boolean
    If busy Then Exit Function
    busy = True
    LoadSettings = LoadSettingsCore(silent)
    busy = False
End Function

Private Function LoadSettingsCore(ByVal silent As Boolean) As Boolean
    Dim p As String, fso As Object, d As Document, x As Document, wasOpen As Boolean
    p = SettingsPath()
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FileExists(p) Then
        If Not silent Then Msg U("Kh`00F4ng t`00ECm th`1EA5y file thi`1EBFt `0111`1EB7t:") & vbCr & p & vbCr & vbCr & U("H`00E3y ch`1EA1y l`1EA1i b`1ED9 c`00E0i, ho`1EB7c b`1EA5m `201CCh`1ECDn file thi`1EBFt `0111`1EB7t`201D tr`00EAn th`1EBB TH`1EC2 TH`1EE8C VB."), 48
        Exit Function
    End If
    On Error GoTo EH
    For Each x In Application.Documents
        If StrComp(x.FullName, p, vbTextCompare) = 0 Then
            Set d = x
            wasOpen = True
            Exit For
        End If
    Next
    If d Is Nothing Then
        Set d = Application.Documents.Open(FileName:=p, ReadOnly:=True, AddToRecentFiles:=False, Visible:=False)
    End If
    If d.Tables.Count < 4 Then
        If Not wasOpen Then d.Close SaveChanges:=wdDoNotSaveChanges
        If Not silent Then Msg U("File thi`1EBFt `0111`1EB7t ph`1EA3i c`00F3 `0111`1EE7 4 b`1EA3ng: th`00F4ng s`1ED1, c`01A1 quan, ng`01B0`1EDDi k`00FD, lo`1EA1i v`0103n b`1EA3n."), 48
        Exit Function
    End If
    ReadProfiles d.Tables(1)
    Set gCQ = ReadRows(d.Tables(2), Array("MA", "KHOI", "DONG_TREN", "TEN", "KY_HIEU", "DIA_DANH", "TEN_DAY_DU", "TAP_THE", "CHUC_VU_DAU", "LUU"))
    Set gNK = ReadRows(d.Tables(3), Array("MA_CQ", "HO_TEN", "CHUC_VU", "HT_MAC_DINH"))
    Set gLoai = ReadRows(d.Tables(4), Array("KHOI", "TEN", "VIET_TAT", "KINH_GUI", "HIEN_TEN_LOAI", "NOI_NHAN_DAU", "KHUNG"))
    If Not wasOpen Then d.Close SaveChanges:=wdDoNotSaveChanges
    gLoaded = True
    RestoreSel
    LoadSettingsCore = True
    Exit Function
EH:
    If Not silent Then Msg U("L`1ED7i khi `0111`1ECDc file thi`1EBFt `0111`1EB7t: ") & Err.Description, 16
    On Error Resume Next
    If Not wasOpen Then
        If Not d Is Nothing Then d.Close SaveChanges:=wdDoNotSaveChanges
    End If
End Function

Private Sub ReadProfiles(t As Table)
    Dim nC As Long, c As Long, r As Long, code As String, key As String, pd As Object
    Dim codes() As String
    Set gProf = NewDict()
    nC = t.Rows(1).Cells.Count
    ReDim codes(1 To nC)
    For c = 3 To nC
        code = UCase$(CellT(t, 1, c))
        codes(c) = code
        If Len(code) > 0 Then
            If Not gProf.Exists(code) Then gProf.Add code, NewDict()
        End If
    Next
    For r = 2 To t.Rows.Count
        key = UCase$(CellT(t, r, 1))
        If Len(key) > 0 And Left$(key, 1) <> "#" Then
            For c = 3 To nC
                If Len(codes(c)) > 0 Then
                    Set pd = gProf(codes(c))
                    pd(key) = CellT(t, r, c)
                End If
            Next
        End If
    Next
End Sub

Private Function ReadRows(t As Table, keys As Variant) As Collection
    Dim res As New Collection, r As Long, k As Long, d As Object, first As String
    For r = 2 To t.Rows.Count
        first = CellT(t, r, 1)
        If Len(first) > 0 And Left$(first, 1) <> "#" Then
            Set d = NewDict()
            For k = 0 To UBound(keys)
                d(keys(k)) = CellT(t, r, k + 1)
            Next
            res.Add d
        End If
    Next
    Set ReadRows = res
End Function

' ================= Lua chon hien tai =================
Public Function CurCQ() As Object
    If gCQ Is Nothing Then Exit Function
    If gSelCQ >= 1 And gSelCQ <= gCQ.Count Then Set CurCQ = gCQ(gSelCQ)
End Function

Public Function CurNK() As Object
    If gNK Is Nothing Then Exit Function
    If gSelNK >= 1 And gSelNK <= gNK.Count Then Set CurNK = gNK(gSelNK)
End Function

Public Function CurLoai() As Object
    If gLoai Is Nothing Then Exit Function
    If gSelLoai >= 1 And gSelLoai <= gLoai.Count Then Set CurLoai = gLoai(gSelLoai)
End Function

Public Function CurKhoi() As String
    Dim d As Object
    Set d = CurCQ()
    If Not d Is Nothing Then CurKhoi = UCase$(Trim$(DV(d, "KHOI")))
End Function

Public Function PV(ByVal key As String) As String
    Dim k As String
    If gProf Is Nothing Then Exit Function
    k = CurKhoi()
    If gProf.Exists(k) Then PV = DV(gProf(k), UCase$(key))
End Function

Public Function PNum(ByVal key As String, ByVal dflt As Double) As Double
    PNum = Num(PV(key), dflt)
End Function

Public Function LoaiIdx() As Collection
    Dim c As New Collection, i As Long, k As String
    k = CurKhoi()
    If Not gLoai Is Nothing Then
        For i = 1 To gLoai.Count
            If InKhoi(DV(gLoai(i), "KHOI"), k) Then c.Add i
        Next
    End If
    Set LoaiIdx = c
End Function

Public Function NKIdx() As Collection
    Dim c As New Collection, i As Long, m As String, d As Object
    Set d = CurCQ()
    If Not d Is Nothing Then
        If Not gNK Is Nothing Then
            m = DV(d, "MA")
            For i = 1 To gNK.Count
                If StrComp(DV(gNK(i), "MA_CQ"), m, vbTextCompare) = 0 Then c.Add i
            Next
        End If
    End If
    Set NKIdx = c
End Function

Private Function NKKey(ByVal i As Long) As String
    NKKey = DV(gNK(i), "HO_TEN") & "|" & DV(gNK(i), "CHUC_VU")
End Function

Public Sub FixLoaiNK(ByVal loaiTen As String, ByVal nkKey As String)
    Dim c As Collection, i As Long
    Set c = LoaiIdx()
    gSelLoai = 0
    For i = 1 To c.Count
        If StrComp(DV(gLoai(c(i)), "TEN"), loaiTen, vbTextCompare) = 0 Then
            gSelLoai = c(i)
            Exit For
        End If
    Next
    If gSelLoai = 0 And c.Count > 0 Then gSelLoai = c(1)
    Set c = NKIdx()
    gSelNK = 0
    For i = 1 To c.Count
        If NKKey(c(i)) = nkKey Then
            gSelNK = c(i)
            Exit For
        End If
    Next
    If gSelNK = 0 And c.Count > 0 Then gSelNK = c(1)
End Sub

Public Sub SaveSel()
    On Error Resume Next
    SaveSetting APP_KEY, "Chon", "CQ", HexEnc(DV(CurCQ(), "MA"))
    SaveSetting APP_KEY, "Chon", "Loai", HexEnc(DV(CurLoai(), "TEN"))
    If gSelNK > 0 Then SaveSetting APP_KEY, "Chon", "NK", HexEnc(NKKey(gSelNK))
    SaveSetting APP_KEY, "Chon", "HT", CStr(gSelHT)
End Sub

Public Sub RestoreSel()
    Dim s As String, i As Long
    gSelCQ = 0: gSelLoai = 0: gSelNK = 0
    If gCQ Is Nothing Then Exit Sub
    If gCQ.Count = 0 Then Exit Sub
    s = HexDec(GetSetting(APP_KEY, "Chon", "CQ", ""))
    For i = 1 To gCQ.Count
        If DV(gCQ(i), "MA") = s Then
            gSelCQ = i
            Exit For
        End If
    Next
    If gSelCQ = 0 Then gSelCQ = 1
    FixLoaiNK HexDec(GetSetting(APP_KEY, "Chon", "Loai", "")), HexDec(GetSetting(APP_KEY, "Chon", "NK", ""))
    gSelHT = Val(GetSetting(APP_KEY, "Chon", "HT", "0"))
    If gSelHT < 0 Or gSelHT > 7 Then gSelHT = 0
End Sub

Public Function CheckReady(Optional ByVal needNK As Boolean = True) As Boolean
    If Not gLoaded Then
        If Not LoadSettings(False) Then Exit Function
    End If
    If CurCQ() Is Nothing Then
        Msg U("Ch`01B0a ch`1ECDn c`01A1 quan ban h`00E0nh (th`1EBB TH`1EC2 TH`1EE8C VB)."), 48
        Exit Function
    End If
    If Not gProf.Exists(CurKhoi()) Then
        Msg U("Kh`1ED1i `201C") & CurKhoi() & U("`201D c`1EE7a c`01A1 quan `0111ang ch`1ECDn ch`01B0a c`00F3 c`1ED9t trong B`1EA3ng 1 (th`00F4ng s`1ED1 th`1EC3 th`1EE9c) c`1EE7a file thi`1EBFt `0111`1EB7t."), 48
        Exit Function
    End If
    If CurLoai() Is Nothing Then
        Msg U("Ch`01B0a ch`1ECDn lo`1EA1i v`0103n b`1EA3n (ho`1EB7c B`1EA3ng 4 ch`01B0a c`00F3 lo`1EA1i v`0103n b`1EA3n cho kh`1ED1i ") & CurKhoi() & ").", 48
        Exit Function
    End If
    If needNK And CurNK() Is Nothing Then
        Msg U("Ch`01B0a ch`1ECDn ng`01B0`1EDDi k`00FD (ho`1EB7c B`1EA3ng 3 ch`01B0a c`00F3 ng`01B0`1EDDi k`00FD cho c`01A1 quan n`00E0y)."), 48
        Exit Function
    End If
    CheckReady = True
End Function

Public Function HasDoc() As Boolean
    If Application.Documents.Count = 0 Then
        Msg U("Ch`01B0a c`00F3 v`0103n b`1EA3n n`00E0o `0111ang m`1EDF."), 48
    Else
        HasDoc = True
    End If
End Function

Public Sub BeginUndo(ByVal nm As String)
    On Error Resume Next
    Application.UndoRecord.StartCustomRecord nm
End Sub

Public Sub EndUndo()
    On Error Resume Next
    Application.UndoRecord.EndCustomRecord
End Sub
