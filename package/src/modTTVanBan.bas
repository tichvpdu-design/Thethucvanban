Attribute VB_Name = "modTTVanBan"
' Add-in THE THUC VAN BAN - dung tieu de, ten loai, chu ky, dinh dang van ban
Option Explicit

Private gClaimed As Boolean

' ================= Tien ich dinh dang =================
Public Function FontName() As String
    FontName = PV("FONT")
    If Len(FontName) = 0 Then FontName = "Times New Roman"
End Function

Private Function CMp(ByVal x As Double) As Single
    CMp = CentimetersToPoints(x)
End Function

Private Function MMp(ByVal x As Double) As Single
    MMp = MillimetersToPoints(x)
End Function

Public Function PageTextWidth(doc As Document) As Single
    With doc.Sections(1).PageSetup
        PageTextWidth = .PageWidth - .LeftMargin - .RightMargin
    End With
End Function

Public Sub SetLine(pf As ParagraphFormat, ByVal spec As String)
    Dim s As String, v As Double
    s = LCase$(Trim$(spec))
    If InStr(s, "pt") > 0 Then
        pf.LineSpacingRule = wdLineSpaceExactly
        pf.LineSpacing = Num(s, 18)
    Else
        v = Num(s, 1)
        If v <= 1.001 Then
            pf.LineSpacingRule = wdLineSpaceSingle
        Else
            pf.LineSpacingRule = wdLineSpaceMultiple
            pf.LineSpacing = LinesToPoints(v)
        End If
    End If
End Sub

Private Function IsGachChan() As Boolean
    IsGachChan = (InStr(1, PV("KIEU_GACH_TIEU_DE"), "GACH", vbTextCompare) > 0)
End Function

Public Function IsCV() As Boolean
    IsCV = Not IsYes(DV(CurLoai(), "HIEN_TEN_LOAI"))
End Function

' Bo **dam** va __nghieng__ ra khoi chuoi, ghi lai vi tri
Private Function StripMarks(ByVal s As String, segs As Collection) As String
    Dim out As String, i As Long, tk As String, j As Long, inner As String
    i = 1
    Do While i <= Len(s)
        tk = Mid$(s, i, 2)
        j = 0
        If tk = "**" Or tk = "__" Then j = InStr(i + 2, s, tk)
        If j > 0 Then
            inner = Mid$(s, i + 2, j - i - 2)
            segs.Add Array(Len(out), Len(inner), tk)
            out = out & inner
            i = j + 2
        Else
            out = out & Mid$(s, i, 1)
            i = i + 1
        End If
    Loop
    StripMarks = out
End Function

Public Sub HighlightDots(doc As Document, r As Range)
    Dim t As String, p As Long, q As Long
    t = r.Text
    p = InStr(1, t, "...")
    Do While p > 0
        q = p
        Do While q <= Len(t)
            If Mid$(t, q, 1) <> "." Then Exit Do
            q = q + 1
        Loop
        doc.Range(r.Start + p - 1, r.Start + q - 1).HighlightColorIndex = wdYellow
        p = InStr(q, t, "...")
    Loop
    p = InStr(1, t, ChrW(8230))
    Do While p > 0
        doc.Range(r.Start + p - 1, r.Start + p).HighlightColorIndex = wdYellow
        p = InStr(p + 1, t, ChrW(8230))
    Loop
End Sub

' Them mot doan vao cuoi van ban
Public Function AddP(doc As Document, ByVal txt As String, ByVal align As Long, ByVal sz As Single, _
    ByVal b As Boolean, ByVal it As Boolean, ByVal before As Single, ByVal after As Single, _
    ByVal lineSpec As String, ByVal indCm As Double) As Range
    Dim r As Range, pr As Range, segs As New Collection, plain As String, sg As Variant, i As Long
    Set r = doc.Paragraphs(doc.Paragraphs.Count).Range
    If gClaimed Or Len(r.Text) > 1 Then
        r.InsertParagraphAfter
    End If
    gClaimed = True
    plain = StripMarks(txt, segs)
    Set pr = doc.Paragraphs(doc.Paragraphs.Count).Range
    pr.Collapse wdCollapseStart
    If Len(plain) > 0 Then pr.InsertAfter plain
    Set r = doc.Paragraphs(doc.Paragraphs.Count).Range
    With r.Font
        .Name = FontName()
        .Size = sz
        .Bold = b
        .Italic = it
        .Underline = wdUnderlineNone
    End With
    r.HighlightColorIndex = wdNoHighlight
    With r.ParagraphFormat
        .Borders.Enable = False
        .Alignment = align
        .LeftIndent = 0
        .RightIndent = 0
        .FirstLineIndent = CMp(indCm)
        .SpaceBefore = before
        .SpaceAfter = after
    End With
    SetLine r.ParagraphFormat, lineSpec
    For i = 1 To segs.Count
        sg = segs(i)
        With doc.Range(r.Start + sg(0), r.Start + sg(0) + sg(1)).Font
            If sg(2) = "**" Then .Bold = True Else .Italic = True
        End With
    Next
    HighlightDots doc, r
    Set AddP = r
End Function

' ================= Dong trong o bang =================
Private Function LS(ByVal txt As String, ByVal sz As Single, ByVal b As Boolean, ByVal it As Boolean, _
    ByVal ul As Boolean, ByVal align As Long, Optional ByVal kind As String = "", _
    Optional ByVal ratio As Double = 1, Optional ByVal minCm As Double = 0, _
    Optional ByVal refFrom As Long = 0, Optional ByVal refTo As Long = 0) As Variant
    LS = Array(txt, sz, b, it, ul, align, kind, ratio, minCm, refFrom, refTo)
End Function

Private Sub WriteCell(doc As Document, c As Cell, specs As Collection)
    Dim s As String, i As Long, sp As Variant, r As Range
    For i = 1 To specs.Count
        sp = specs(i)
        If i > 1 Then s = s & vbCr
        s = s & CStr(sp(0))
    Next
    c.Range.Text = s
    c.VerticalAlignment = wdCellAlignVerticalTop
    For i = 1 To specs.Count
        sp = specs(i)
        Set r = c.Range.Paragraphs(i).Range
        With r.Font
            .Name = FontName()
            .Size = sp(1)
            .Bold = sp(2)
            .Italic = sp(3)
            If sp(4) Then .Underline = wdUnderlineSingle Else .Underline = wdUnderlineNone
        End With
        r.HighlightColorIndex = wdNoHighlight
        With r.ParagraphFormat
            .Borders.Enable = False
            .Alignment = sp(5)
            .LeftIndent = 0
            .RightIndent = 0
            .FirstLineIndent = 0
            .SpaceBefore = 0
            .SpaceAfter = 0
            .LineSpacingRule = wdLineSpaceSingle
        End With
        If sp(6) = "KE" Then
            r.Font.Size = 2
            r.ParagraphFormat.LineSpacingRule = wdLineSpaceExactly
            r.ParagraphFormat.LineSpacing = 3
        Else
            HighlightDots doc, r
        End If
    Next
End Sub

' Do be rong dong chu (pt)
Private Function TextWidthPt(doc As Document, pr As Range, ByVal sz As Single) As Single
    Dim t As String, a As Range, x1 As Single, x2 As Single
    t = CleanTxt(pr.Text)
    If Len(t) = 0 Then Exit Function
    On Error GoTo FB
    Set a = doc.Range(pr.Start, pr.Start + Len(t))
    x1 = a.Characters(1).Information(wdHorizontalPositionRelativeToPage)
    a.Collapse wdCollapseEnd
    x2 = a.Information(wdHorizontalPositionRelativeToPage)
    If x1 >= 0 And x2 > x1 Then
        TextWidthPt = x2 - x1
        Exit Function
    End If
FB:
    TextWidthPt = Len(t) * sz * 0.55
End Function

Private Sub SetKe(r As Range, ByVal leftInd As Single, ByVal rightInd As Single)
    If leftInd < 0 Then leftInd = 0
    If rightInd < 0 Then rightInd = 0
    r.ParagraphFormat.LeftIndent = leftInd
    r.ParagraphFormat.RightIndent = rightInd
    With r.ParagraphFormat.Borders(wdBorderTop)
        .LineStyle = wdLineStyleSingle
        .LineWidth = wdLineWidth075pt
        .Color = wdColorAutomatic
    End With
End Sub

Private Sub DrawKeCell(doc As Document, tbl As Table, c As Cell, specs As Collection)
    Dim i As Long, k As Long, sp As Variant, spk As Variant, w As Single, wk As Single, avail As Single
    avail = c.Width - tbl.LeftPadding - tbl.RightPadding
    For i = 1 To specs.Count
        sp = specs(i)
        If sp(6) = "KE" Then
            w = 0
            For k = sp(9) To sp(10)
                If k >= 1 And k <= specs.Count Then
                    spk = specs(k)
                    wk = TextWidthPt(doc, c.Range.Paragraphs(k).Range, CSng(spk(1)))
                    If wk > w Then w = wk
                End If
            Next
            w = w * sp(7)
            If w < CMp(sp(8)) Then w = CMp(sp(8))
            If w > avail Then w = avail
            If sp(5) = wdAlignParagraphRight Then
                SetKe c.Range.Paragraphs(i).Range, avail - w, 0
            Else
                SetKe c.Range.Paragraphs(i).Range, (avail - w) / 2, (avail - w) / 2
            End If
        End If
    Next
End Sub

' ================= So, ky hieu, ngay thang =================
Public Function KyHieu(ByVal so As String, ByVal laCV As Boolean) As String
    Dim m As String
    If laCV Then m = PV("MAU_KY_HIEU_CV") Else m = PV("MAU_KY_HIEU")
    If Len(m) = 0 Then m = "{SO}-{LOAI}/{CQ}"
    so = Trim$(so)
    If Len(so) = 0 Then
        so = "      "
    ElseIf IsNumeric(so) Then
        If Val(so) < 10 Then so = "0" & CStr(Val(so))
    End If
    m = Replace(m, "{SO}", so)
    m = Replace(m, "{LOAI}", DV(CurLoai(), "VIET_TAT"))
    m = Replace(m, "{CQ}", DV(CurCQ(), "KY_HIEU"))
    KyHieu = m
End Function

Public Function SoLine(ByVal so As String) As String
    Dim pre As String
    pre = PV("TIEN_TO_SO")
    If Len(pre) = 0 Then pre = U("S`1ED1")
    SoLine = pre & " " & KyHieu(so, IsCV())
End Function

Public Function DateLine(ByVal d As String, ByVal m As String, ByVal y As String) As String
    d = Trim$(d): m = Trim$(m): y = Trim$(y)
    If Len(d) = 0 Then
        d = "     "
    ElseIf Val(d) < 10 Then
        d = "0" & CStr(Val(d))
    End If
    If Len(m) = 0 Then
        m = "     "
    ElseIf Val(m) < 3 Then
        m = "0" & CStr(Val(m))
    End If
    If Len(y) = 0 Then y = CStr(Year(Now))
    DateLine = DV(CurCQ(), "DIA_DANH") & U(", ng`00E0y ") & d & U(" th`00E1ng ") & m & U(" n`0103m ") & y
End Function

Private Sub AddTyCV(col As Collection, tyCV As Collection)
    Dim i As Long, pre As String, t As String, sz As Single, itl As Boolean
    If tyCV Is Nothing Then Exit Sub
    If tyCV.Count = 0 Then Exit Sub
    pre = PV("TIEN_TO_TRICH_YEU_CV")
    sz = PNum("CO_TRICH_YEU_CV", 12)
    itl = IsYes(PV("TRICH_YEU_CV_NGHIENG"))
    For i = 1 To tyCV.Count
        t = tyCV(i)
        If i = 1 And Len(pre) > 0 Then t = pre & " " & t
        col.Add LS(t, sz, False, itl, False, wdAlignParagraphCenter)
    Next
End Sub

' ================= Khoi tieu de (bang 2 cot dau van ban) =================
Public Sub FillHeader(doc As Document, tbl As Table, ByVal so As String, ByVal ngay As String, _
    ByVal thang As String, ByVal nam As String, tyCV As Collection)
    Dim cq As Object, twoRows As Boolean, nRows As Long, i As Long, x As Variant
    Dim L1 As New Collection, R1 As New Collection, L2 As New Collection, R2 As New Collection
    Dim szL As Single, al As Long, nTop As Long, nTen As Long, ratio As Double
    Dim avail As Single, wL As Single, gach As Boolean

    Set cq = CurCQ()
    twoRows = IsYes(PV("NGAY_CUNG_HANG_SO"))
    szL = PNum("CO_GOC_TRAI", 13)
    gach = IsGachChan()

    ' --- cot trai: cap tren / co quan chu quan, ten co quan
    For Each x In SplitLines(DV(cq, "DONG_TREN"))
        L1.Add LS(CStr(x), szL, False, False, False, wdAlignParagraphCenter)
    Next
    nTop = L1.Count
    For Each x In SplitLines(DV(cq, "TEN"))
        L1.Add LS(CStr(x), szL, True, False, False, wdAlignParagraphCenter)
    Next
    nTen = L1.Count
    If Len(PV("DAU_SAO")) > 0 Then L1.Add LS(PV("DAU_SAO"), szL, False, False, False, wdAlignParagraphCenter)
    ratio = PNum("KE_DUOI_CO_QUAN", 0)
    If ratio > 0 And nTen > nTop Then L1.Add LS("", 2, False, False, False, wdAlignParagraphCenter, "KE", ratio, 1.2, nTop + 1, nTen)
    If twoRows Then
        L2.Add LS(SoLine(so), szL, False, False, False, wdAlignParagraphCenter)
        AddTyCV L2, tyCV
    Else
        L1.Add LS(SoLine(so), szL, False, False, False, wdAlignParagraphCenter)
        AddTyCV L1, tyCV
    End If

    ' --- cot phai: tieu de, ngay thang
    If Left$(UCase$(PV("CAN_TIEU_DE")), 2) = "PH" Then al = wdAlignParagraphRight Else al = wdAlignParagraphCenter
    R1.Add LS(PV("TIEU_DE_1"), PNum("CO_TIEU_DE_1", 13), True, False, gach, al)
    If Len(PV("TIEU_DE_2")) > 0 Then R1.Add LS(PV("TIEU_DE_2"), PNum("CO_TIEU_DE_2", 14), True, False, gach, al)
    If Not gach Then
        i = R1.Count
        R1.Add LS("", 2, False, False, False, al, "KE", 1, 0, i, i)
    End If
    If twoRows Then
        R2.Add LS(DateLine(ngay, thang, nam), PNum("CO_NGAY", 14), False, True, False, al)
    Else
        R1.Add LS("", szL, False, False, False, al)
        R1.Add LS(DateLine(ngay, thang, nam), PNum("CO_NGAY", 14), False, True, False, al)
    End If

    ' --- cau truc bang
    If twoRows Then nRows = 2 Else nRows = 1
    Do While tbl.Rows.Count < nRows
        tbl.Rows.Add
    Loop
    Do While tbl.Rows.Count > nRows
        tbl.Rows(tbl.Rows.Count).Delete
    Loop
    tbl.Borders.Enable = False
    tbl.AllowAutoFit = False
    avail = PageTextWidth(doc)
    wL = CMp(PNum("RONG_COT_TRAI", 7))
    For i = 1 To tbl.Rows.Count
        tbl.Rows(i).Cells(1).Width = wL
        tbl.Rows(i).Cells(2).Width = avail - wL
    Next

    WriteCell doc, tbl.Cell(1, 1), L1
    WriteCell doc, tbl.Cell(1, 2), R1
    If twoRows Then
        WriteCell doc, tbl.Cell(2, 1), L2
        WriteCell doc, tbl.Cell(2, 2), R2
        tbl.Cell(2, 1).Range.Paragraphs(1).SpaceBefore = 6
        tbl.Cell(2, 2).Range.Paragraphs(1).SpaceBefore = 6
    End If
    DrawKeCell doc, tbl, tbl.Cell(1, 1), L1
    DrawKeCell doc, tbl, tbl.Cell(1, 2), R1
End Sub

' ================= Ten loai, trich yeu, Kinh gui, khung noi dung =================
Private Sub AddTitle(doc As Document, tyLines As Collection)
    Dim i As Long, r As Range, w As Single, wk As Single, ke As String, avail As Single
    Dim sz As Single, gd As String, n As Long
    sz = PNum("CO_TRICH_YEU", 14)
    gd = PV("GIAN_DONG_TIEU_DE")
    AddP doc, UCase$(DV(CurLoai(), "TEN")), wdAlignParagraphCenter, PNum("CO_TEN_LOAI", 14), True, False, PNum("TRUOC_TEN_LOAI", 12), 0, gd, 0
    For i = 1 To tyLines.Count
        AddP doc, CStr(tyLines(i)), wdAlignParagraphCenter, sz, True, False, 0, 0, gd, 0
    Next
    ke = PV("KIEU_KE_TRICH_YEU")
    If InStr(1, ke, "KENGANG", vbTextCompare) > 0 Then
        Set r = AddP(doc, "", wdAlignParagraphCenter, 2, False, False, 0, 6, "3pt", 0)
        n = doc.Paragraphs.Count
        w = 0
        For i = 1 To tyLines.Count
            wk = TextWidthPt(doc, doc.Paragraphs(n - i).Range, sz)
            If wk > w Then w = wk
        Next
        w = w * PNum("KE_TRICH_YEU_TY_LE", 0.4)
        If w < CMp(3) Then w = CMp(3)
        avail = PageTextWidth(doc)
        If w > avail Then w = avail
        SetKe r, (avail - w) / 2, (avail - w) / 2
    ElseIf Len(ke) > 0 Then
        AddP doc, ke, wdAlignParagraphCenter, sz, False, False, 0, 6, gd, 0
    End If
End Sub

Private Sub AddKinhGui(doc As Document, ByVal kg As String)
    Dim lbl As String
    lbl = kg & ":"
    If IsYes(PV("KINH_GUI_NGHIENG")) Then lbl = "__" & lbl & "__"
    AddP doc, lbl & " ...", wdAlignParagraphCenter, PNum("CO_KINH_GUI", 14), False, False, 12, 6, "1", 0
End Sub

Private Function Tokens(ByVal s As String) As String
    s = Replace(s, "{TEN_DAY_DU}", DV(CurCQ(), "TEN_DAY_DU"))
    s = Replace(s, "{DIA_DANH}", DV(CurCQ(), "DIA_DANH"))
    s = Replace(s, "{NAM}", CStr(Year(Now)))
    Tokens = s
End Function

Private Sub AddBody(doc As Document, ByVal khung As String)
    Dim x As Variant, s As String, al As Long, b As Boolean, it As Boolean, ind As Double
    Dim sz As Single, bf As Single, af As Single, gd As String
    sz = PNum("CO_CHU", 14)
    bf = PNum("CACH_TRUOC", 6)
    af = PNum("CACH_SAU", 0)
    gd = PV("GIAN_DONG")
    If Len(khung) = 0 Then khung = "..."
    For Each x In SplitLines(khung)
        s = Tokens(CStr(x))
        al = wdAlignParagraphJustify
        b = False
        it = False
        ind = PNum("LUI_DAU_DONG", 1)
        If Left$(s, 4) = "[DN]" Then
            b = True: it = True: s = Mid$(s, 5)
        ElseIf Left$(s, 3) = "[G]" Then
            al = wdAlignParagraphCenter: b = True: ind = 0: s = Mid$(s, 4)
        ElseIf Left$(s, 3) = "[C]" Then
            al = wdAlignParagraphCenter: ind = 0: s = Mid$(s, 4)
        ElseIf Left$(s, 3) = "[D]" Then
            b = True: s = Mid$(s, 4)
        ElseIf Left$(s, 3) = "[N]" Then
            it = True: s = Mid$(s, 4)
        ElseIf Left$(s, 3) = "[S]" Then
            al = wdAlignParagraphLeft: ind = 0: s = Mid$(s, 4)
        End If
        AddP doc, s, al, sz, b, it, bf, af, gd, ind
    Next
End Sub

' ================= Chu ky, noi nhan =================
Private Sub AddCV(c As Collection, cv As Collection, ByVal dam As Boolean)
    Dim i As Long, s As String
    For i = 1 To cv.Count
        s = cv(i)
        If StrComp(s, U("ki`00EAm"), vbBinaryCompare) = 0 Then
            c.Add Array(s, False)
        Else
            c.Add Array(s, dam)
        End If
    Next
End Sub

Public Function SigLines() As Collection
    Dim c As New Collection, nk As Object, cq As Object, cv As Collection, cvTxt As String
    Dim tapthe As String, dau As String, isHead As Boolean, mode As Long, cvDam As Boolean
    Dim qTM As String, qKT As String, qTL As String, qTUQ As String, qQ As String, hm As String, tlTo As String

    Set nk = CurNK()
    Set cq = CurCQ()
    Set cv = SplitLines(DV(nk, "CHUC_VU"))
    cvTxt = JoinLines(DV(nk, "CHUC_VU"))
    tapthe = JoinLines(DV(cq, "TAP_THE"))
    dau = JoinLines(DV(cq, "CHUC_VU_DAU"))
    isHead = (StrComp(cvTxt, dau, vbTextCompare) = 0)
    qTM = PV("QH_THAY_MAT"): qKT = PV("QH_KY_THAY"): qTL = PV("QH_THUA_LENH")
    qTUQ = PV("QH_THUA_UY_QUYEN"): qQ = PV("QH_QUYEN")
    cvDam = IsYes(PV("CHUC_VU_DAM"))

    mode = gSelHT
    If mode = 0 Then
        hm = UCase$(Replace(Replace(Replace(Replace(DV(nk, "HT_MAC_DINH"), "/", ""), ".", ""), " ", ""), "+", ""))
        Select Case hm
            Case "TT": mode = 1
            Case "TM": mode = 2
            Case "KT": mode = 3
            Case "TMKT": mode = 4
            Case "TL": mode = 5
            Case "TUQ": mode = 6
            Case "Q": mode = 7
        End Select
    End If
    If mode = 0 Then
        If Len(tapthe) > 0 Then
            If isHead Or Not IsYes(PV("KY_THAY_TRONG_TAP_THE")) Then mode = 2 Else mode = 4
        ElseIf isHead Then
            mode = 1
        Else
            mode = 3
        End If
    End If

    If (mode = 2 Or mode = 4) And (Len(tapthe) = 0 Or Len(qTM) = 0) Then
        Msg U("C`01A1 quan `0111ang ch`1ECDn ch`01B0a khai b`00E1o `201CT`1EADp th`1EC3 l`00E3nh `0111`1EA1o`201D (B`1EA3ng 2) n`00EAn kh`00F4ng k`00FD thay m`1EB7t `0111`01B0`1EE3c. Chuy`1EC3n sang k`00FD tr`1EF1c ti`1EBFp."), 48
        mode = 1
    End If
    If mode = 6 And Len(qTUQ) = 0 Then
        Msg U("Kh`1ED1i ") & CurKhoi() & U(" ch`01B0a khai b`00E1o k`00FD hi`1EC7u `201Cth`1EEBa `1EE7y quy`1EC1n`201D (QH_THUA_UY_QUYEN, B`1EA3ng 1). Chuy`1EC3n sang k`00FD tr`1EF1c ti`1EBFp."), 48
        mode = 1
    End If

    If InStr(1, PV("THUA_LENH_THEO"), "TAP", vbTextCompare) > 0 And Len(tapthe) > 0 Then tlTo = tapthe Else tlTo = dau

    Select Case mode
        Case 1
            AddCV c, cv, True
        Case 2
            c.Add Array(qTM & " " & tapthe, True)
            AddCV c, cv, cvDam
        Case 3
            c.Add Array(qKT & " " & dau, True)
            AddCV c, cv, cvDam
        Case 4
            c.Add Array(qTM & " " & tapthe, True)
            c.Add Array(qKT & " " & dau, True)
            AddCV c, cv, cvDam
        Case 5
            c.Add Array(qTL & " " & tlTo, True)
            AddCV c, cv, cvDam
        Case 6
            c.Add Array(qTUQ & " " & dau, True)
            AddCV c, cv, cvDam
        Case 7
            c.Add Array(qQ & " " & dau, True)
    End Select
    Set SigLines = c
End Function

Public Function NormNoiNhan(src As Collection) As Collection
    Dim c As New Collection, i As Long, s As String
    For i = 1 To src.Count
        s = CleanTxt(CStr(src(i)))
        Do While Len(s) > 0
            If Left$(s, 1) = "-" Or Left$(s, 1) = " " Or Left$(s, 1) = "+" Or Left$(s, 1) = ChrW(8211) Then
                s = Mid$(s, 2)
            Else
                Exit Do
            End If
        Loop
        Do While Len(s) > 0
            If Right$(s, 3) = "..." Then Exit Do
            If InStr(";,. ", Right$(s, 1)) > 0 Then
                s = Left$(s, Len(s) - 1)
            Else
                Exit Do
            End If
        Loop
        If Len(s) > 0 Then c.Add s
    Next
    Set NormNoiNhan = c
End Function

Public Sub DefaultNoiNhan(nn As Collection)
    Dim s As String
    s = DV(CurLoai(), "NOI_NHAN_DAU")
    If Len(s) > 0 Then nn.Add s
    nn.Add "..."
    s = DV(CurCQ(), "LUU")
    If Len(s) = 0 Then s = U("L`01B0u ...")
    nn.Add s
End Sub

Public Sub FillSig(doc As Document, tbl As Table, noiNhan As Collection)
    Dim Lc As New Collection, Rc As New Collection, nn As Collection, i As Long, x As Variant
    Dim kieu As String, sz As Single, szD As Single, szK As Single, lines As Collection, k As Long
    Dim avail As Single, wL As Single, tail As String

    kieu = UCase$(PV("NOI_NHAN_KIEU"))
    sz = PNum("NOI_NHAN_CO", 12)
    szD = PNum("NOI_NHAN_DONG_CO", 11)
    szK = PNum("CO_CHU_KY", 14)
    Lc.Add LS(PV("NOI_NHAN_CHU"), sz, InStr(kieu, "DAM") > 0, InStr(kieu, "NGHIENG") > 0, InStr(kieu, "GACH") > 0, wdAlignParagraphLeft)
    Set nn = NormNoiNhan(noiNhan)
    For i = 1 To nn.Count
        If i < nn.Count Then tail = ";" Else tail = "."
        Lc.Add LS("- " & nn(i) & tail, szD, False, False, False, wdAlignParagraphLeft)
    Next

    Set lines = SigLines()
    For i = 1 To lines.Count
        x = lines(i)
        Rc.Add LS(CStr(x(0)), szK, CBool(x(1)), False, False, wdAlignParagraphCenter)
    Next
    For k = 1 To CLng(PNum("DONG_TRONG_CHU_KY", 5))
        Rc.Add LS("", szK, False, False, False, wdAlignParagraphCenter)
    Next
    Rc.Add LS(DV(CurNK(), "HO_TEN"), szK, True, False, False, wdAlignParagraphCenter)

    Do While tbl.Rows.Count > 1
        tbl.Rows(tbl.Rows.Count).Delete
    Loop
    tbl.Borders.Enable = False
    tbl.AllowAutoFit = False
    avail = PageTextWidth(doc)
    wL = CMp(PNum("RONG_COT_NOI_NHAN", 8))
    tbl.Rows(1).Cells(1).Width = wL
    tbl.Rows(1).Cells(2).Width = avail - wL
    WriteCell doc, tbl.Cell(1, 1), Lc
    WriteCell doc, tbl.Cell(1, 2), Rc
End Sub

' ================= Thiet lap trang =================
Public Sub ApplyPageSetup(doc As Document)
    Dim s As Section
    For Each s In doc.Sections
        With s.PageSetup
            If .Orientation = wdOrientPortrait Then
                .PageWidth = CMp(21)
                .PageHeight = CMp(29.7)
                .TopMargin = MMp(PNum("LE_TREN", 20))
                .BottomMargin = MMp(PNum("LE_DUOI", 20))
                .LeftMargin = MMp(PNum("LE_TRAI", 30))
                .RightMargin = MMp(PNum("LE_PHAI", 15))
                .Gutter = 0
            End If
            .HeaderDistance = MMp(PNum("KC_DAU_TRANG", 10))
        End With
    Next
End Sub

Public Sub ApplyPageNumber(doc As Document)
    Dim h As HeaderFooter, r As Range, f As Field, has As Boolean
    doc.Sections(1).PageSetup.DifferentFirstPageHeaderFooter = True
    Set h = doc.Sections(1).Headers(wdHeaderFooterPrimary)
    has = False
    For Each f In h.Range.Fields
        If f.Type = wdFieldPage Then has = True
    Next
    If Not has Then
        h.Range.Text = ""
        Set r = h.Range
        r.Collapse wdCollapseStart
        h.Range.Fields.Add r, wdFieldPage
    End If
    With h.Range
        .ParagraphFormat.Alignment = wdAlignParagraphCenter
        .Font.Name = FontName()
        .Font.Size = PNum("CO_SO_TRANG", 13)
    End With
End Sub

Public Sub SetupDoc(doc As Document)
    With doc.Styles(wdStyleNormal)
        .Font.Name = FontName()
        .Font.Size = PNum("CO_CHU", 14)
        .ParagraphFormat.SpaceBefore = 0
        .ParagraphFormat.SpaceAfter = 0
        .ParagraphFormat.LineSpacingRule = wdLineSpaceSingle
    End With
    ApplyPageSetup doc
    ApplyPageNumber doc
    On Error Resume Next
    doc.Styles(wdStyleFootnoteText).Font.Name = FontName()
    doc.Styles(wdStyleFootnoteText).Font.Size = PNum("CO_CHU_THICH", 10)
End Sub

' ================= Tim cac khoi trong van ban co san =================
Public Function HeaderTable(doc As Document) As Table
    Dim t As Table
    If doc.Tables.Count = 0 Then Exit Function
    Set t = doc.Tables(1)
    If Len(CleanTxt(doc.Range(0, t.Range.Start).Text)) = 0 Then Set HeaderTable = t
End Function

Public Function SigTable(doc As Document) As Table
    Dim i As Long, t As Table, h As Table, hStart As Long
    Set h = HeaderTable(doc)
    hStart = -1
    If Not h Is Nothing Then hStart = h.Range.Start
    For i = 1 To doc.Tables.Count
        Set t = doc.Tables(i)
        If t.Range.Start <> hStart Then
            If InStr(1, t.Range.Text, U("N`01A1i nh`1EADn"), vbTextCompare) > 0 Then
                Set SigTable = t
                Exit Function
            End If
        End If
    Next
End Function

Public Function BodyRange(doc As Document) As Range
    Dim s As Long, e As Long, t As Table
    Set t = HeaderTable(doc)
    If Not t Is Nothing Then s = t.Range.End
    Set t = SigTable(doc)
    If t Is Nothing Then e = doc.Content.End Else e = t.Range.Start
    If e < s Then e = doc.Content.End
    Set BodyRange = doc.Range(s, e)
End Function

Private Function IsTenLoai(ByVal t As String) As Boolean
    Dim i As Long
    If gLoai Is Nothing Then Exit Function
    For i = 1 To gLoai.Count
        If StrComp(t, UCase$(DV(gLoai(i), "TEN")), vbBinaryCompare) = 0 Then
            IsTenLoai = True
            Exit Function
        End If
    Next
End Function

Private Function IsKinhGui(ByVal t As String) As Boolean
    IsKinhGui = (StrComp(Left$(t, 8), U("K`00EDnh g`1EEDi"), vbTextCompare) = 0) Or (StrComp(Left$(t, 10), U("K`00EDnh tr`00ECnh"), vbTextCompare) = 0)
End Function

Public Function IsRomanHead(ByVal t As String) As Boolean
    Dim p As Long, h As String, i As Long
    p = InStr(t, ".")
    If p < 2 Or p > 6 Then Exit Function
    h = Left$(t, p - 1)
    For i = 1 To Len(h)
        If InStr("IVXL", Mid$(h, i, 1)) = 0 Then Exit Function
    Next
    IsRomanHead = (StrComp(t, UCase$(t), vbBinaryCompare) = 0)
End Function

Private Function ConfirmKhoi(doc As Document) As Boolean
    Dim t As Table, a() As String
    ConfirmKhoi = True
    Set t = HeaderTable(doc)
    If t Is Nothing Then Exit Function
    a = Split(Trim$(PV("TIEU_DE_1")), " ")
    If UBound(a) < 0 Then Exit Function
    If InStr(1, t.Range.Text, a(0), vbTextCompare) = 0 Then
        ConfirmKhoi = (Msg(U("Ti`00EAu `0111`1EC1 c`1EE7a v`0103n b`1EA3n `0111ang m`1EDF kh`00F4ng kh`1EDBp v`1EDBi kh`1ED1i c`1EE7a c`01A1 quan `0111ang ch`1ECDn (") & JoinLines(DV(CurCQ(), "TEN")) & ")." & vbCr & U("V`1EABn ti`1EBFp t`1EE5c?"), 4 + 48) = 6)
    End If
End Function

' ================= 1. TAO VAN BAN MOI =================
Public Sub TaoVanBanMoi()
    Dim doc As Document, t As Table, ty As New Collection, ty2 As New Collection, nn As New Collection, lo As Object
    On Error GoTo EH
    If Not CheckReady(True) Then Exit Sub
    Set lo = CurLoai()
    Set doc = Application.Documents.Add
    doc.ActiveWindow.View.Type = wdPrintView
    SetupDoc doc
    gClaimed = False
    Set t = doc.Tables.Add(doc.Paragraphs(1).Range, 1, 2)
    gClaimed = False
    If IsCV() Then ty.Add "..."
    FillHeader doc, t, "", "", CStr(Month(Now)), CStr(Year(Now)), ty
    If Not IsCV() Then
        ty2.Add "..."
        AddTitle doc, ty2
    End If
    If Len(DV(lo, "KINH_GUI")) > 0 Then AddKinhGui doc, DV(lo, "KINH_GUI")
    AddBody doc, DV(lo, "KHUNG")
    AddP doc, "", wdAlignParagraphLeft, PNum("CO_CHU", 14), False, False, 0, 0, "1", 0
    AddP doc, "", wdAlignParagraphLeft, PNum("CO_CHU", 14), False, False, 0, 0, "1", 0
    Set t = doc.Tables.Add(doc.Paragraphs(doc.Paragraphs.Count).Range, 1, 2)
    gClaimed = False
    DefaultNoiNhan nn
    FillSig doc, t, nn
    doc.Range(0, 0).Select
    Exit Sub
EH:
    Msg U("L`1ED7i khi t`1EA1o v`0103n b`1EA3n: ") & Err.Description, 16
End Sub

' ================= 2. DINH DANG TOAN VAN BAN =================
Private Function FormatBody(doc As Document) As Long
    Dim p As Paragraph, r As Range, t As String, st As Long, sigStart As Long, sg As Table
    Dim fn As String, sz As Single, bf As Single, af As Single, gd As String, ind As Double
    Dim seenTen As Boolean, kgSeen As Boolean, n As Long, szTy As Single, damLM As Boolean, al As Long

    fn = FontName()
    sz = PNum("CO_CHU", 14)
    bf = PNum("CACH_TRUOC", 6)
    af = PNum("CACH_SAU", 0)
    gd = PV("GIAN_DONG")
    ind = PNum("LUI_DAU_DONG", 1)
    szTy = PNum("CO_TRICH_YEU", 14)
    damLM = IsYes(PV("DAM_DE_MUC_LA_MA"))
    Set sg = SigTable(doc)
    If sg Is Nothing Then sigStart = doc.Content.End + 1 Else sigStart = sg.Range.Start

    st = 0
    For Each p In doc.Paragraphs
        Set r = p.Range
        If r.Tables.Count > 0 Then
            r.Font.Name = fn
        ElseIf r.Start >= sigStart Then
            r.Font.Name = fn
        Else
            t = CleanTxt(r.Text)
            al = p.Alignment
            If st = 0 Then
                If Len(t) = 0 Then
                    r.Font.Name = fn
                ElseIf IsTenLoai(t) Then
                    r.Font.Name = fn
                    r.Font.Size = PNum("CO_TEN_LOAI", 14)
                    r.Font.Bold = True
                    p.Alignment = wdAlignParagraphCenter
                    seenTen = True
                ElseIf Left$(t, 3) = "---" Then
                    r.Font.Name = fn
                ElseIf IsKinhGui(t) Then
                    r.Font.Name = fn
                    r.Font.Size = PNum("CO_KINH_GUI", 14)
                    kgSeen = True
                ElseIf kgSeen And Left$(t, 1) = "-" Then
                    r.Font.Name = fn
                    r.Font.Size = PNum("CO_KINH_GUI", 14)
                ElseIf al = wdAlignParagraphCenter Then
                    r.Font.Name = fn
                    If seenTen Then r.Font.Size = szTy
                Else
                    st = 1
                End If
            End If
            If st = 1 Then
                n = n + 1
                r.Font.Name = fn
                r.Font.Size = sz
                With r.ParagraphFormat
                    .SpaceBefore = bf
                    .SpaceAfter = af
                    If al <> wdAlignParagraphCenter And al <> wdAlignParagraphRight Then
                        .Alignment = wdAlignParagraphJustify
                        .LeftIndent = 0
                        .RightIndent = 0
                        .FirstLineIndent = CMp(ind)
                    End If
                End With
                SetLine r.ParagraphFormat, gd
                If damLM Then
                    If IsRomanHead(t) Then r.Font.Bold = True
                End If
            End If
        End If
    Next
    FormatBody = n
End Function

Private Sub FormatFootnotes(doc As Document)
    Dim f As Footnote
    For Each f In doc.Footnotes
        With f.Range
            .Font.Name = FontName()
            .Font.Size = PNum("CO_CHU_THICH", 10)
            .ParagraphFormat.Alignment = wdAlignParagraphJustify
            .ParagraphFormat.SpaceBefore = 0
            .ParagraphFormat.SpaceAfter = 0
            .ParagraphFormat.LineSpacingRule = wdLineSpaceSingle
        End With
    Next
End Sub

Public Sub DinhDangToanVanBan()
    Dim doc As Document, n As Long
    On Error GoTo EH
    If Not HasDoc() Then Exit Sub
    If Not CheckReady(False) Then Exit Sub
    Set doc = ActiveDocument
    If Not ConfirmKhoi(doc) Then Exit Sub
    BeginUndo U("`0110`1ECBnh d`1EA1ng v`0103n b`1EA3n")
    SetupDoc doc
    n = FormatBody(doc)
    FormatFootnotes doc
    EndUndo
    Msg U("`0110`00E3 `0111`1ECBnh d`1EA1ng theo th`1EC3 th`1EE9c kh`1ED1i ") & CurKhoi() & ":" & vbCr & _
        U("- Kh`1ED5 gi`1EA5y, l`1EC1, s`1ED1 trang, ph`00F4ng ch`1EEF;") & vbCr & _
        "- " & n & U(" `0111o`1EA1n n`1ED9i dung (c`1EE1 ch`1EEF, gi`00E3n d`00F2ng, l`00F9i `0111`1EA7u d`00F2ng, c`0103n `0111`1EC1u);") & vbCr & _
        U("- Ch`00FA th`00EDch cu`1ED1i trang.") & vbCr & vbCr & _
        U("Ti`00EAu `0111`1EC1 v`00E0 kh`1ED1i ch`1EEF k`00FD gi`1EEF nguy`00EAn. Mu`1ED1n d`1EF1ng l`1EA1i theo thi`1EBFt `0111`1EB7t, b`1EA5m `201CL`00E0m l`1EA1i ti`00EAu `0111`1EC1`201D, `201CL`00E0m l`1EA1i ch`1EEF k`00FD`201D.") & vbCr & _
        U("Mu`1ED1n quay l`1EA1i: b`1EA5m Ctrl+Z."), 64
    Exit Sub
EH:
    EndUndo
    Msg U("L`1ED7i khi `0111`1ECBnh d`1EA1ng: ") & Err.Description, 16
End Sub

' ================= 3. LAM LAI TIEU DE =================
Private Sub ParseHeader(ByVal txt As String, so As String, d As String, m As String, y As String)
    Dim re As Object, mc As Object
    txt = Replace(Replace(txt, Chr(7), " "), vbCr, " ")
    On Error Resume Next
    Set re = CreateObject("VBScript.RegExp")
    If re Is Nothing Then Exit Sub
    re.IgnoreCase = True
    re.Global = False
    re.Pattern = U("S[`1ED1`1ED0]\s*:?\s*([0-9]*)")
    Set mc = re.Execute(txt)
    If mc.Count > 0 Then so = mc(0).SubMatches(0)
    re.Pattern = U("ng[`00E0`00C0]y\s*([0-9]*)\s*th[`00E1`00C1]ng\s*([0-9]*)\s*n[`0103`0102]m\s*([0-9]{4})")
    Set mc = re.Execute(txt)
    If mc.Count > 0 Then
        d = mc(0).SubMatches(0)
        m = mc(0).SubMatches(1)
        y = mc(0).SubMatches(2)
    End If
End Sub

Private Function StripPrefixTY(ByVal s As String) As String
    If StrComp(Left$(s, 3), "V/v", vbTextCompare) = 0 Then
        s = Mid$(s, 4)
    ElseIf StrComp(Left$(s, 7), U("v`1EC1 vi`1EC7c"), vbTextCompare) = 0 Then
        s = Mid$(s, 8)
    End If
    StripPrefixTY = Trim$(s)
End Function

Private Sub CollectTyCV(t As Table, ty As Collection)
    Dim i As Long, c As Cell, p As Paragraph, s As String, after As Boolean
    On Error Resume Next
    For i = 1 To t.Rows.Count
        Set c = Nothing
        Set c = t.Cell(i, 1)
        If Not c Is Nothing Then
            For Each p In c.Range.Paragraphs
                s = CleanTxt(p.Range.Text)
                If after Then
                    If Len(s) > 0 And s <> "*" And StrComp(s, UCase$(s), vbBinaryCompare) <> 0 Then ty.Add StripPrefixTY(s)
                ElseIf StrComp(Left$(s, 2), U("S`1ED1"), vbTextCompare) = 0 Then
                    after = True
                End If
            Next
        End If
    Next
End Sub

Public Sub LamLaiTieuDe()
    Dim doc As Document, t As Table, so As String, d As String, m As String, y As String
    Dim ty As New Collection, ok As Boolean
    On Error GoTo EH
    If Not HasDoc() Then Exit Sub
    If Not CheckReady(False) Then Exit Sub
    Set doc = ActiveDocument
    doc.ActiveWindow.View.Type = wdPrintView
    BeginUndo U("L`00E0m l`1EA1i ti`00EAu `0111`1EC1")
    Set t = HeaderTable(doc)
    If Not t Is Nothing Then
        ParseHeader t.Range.Text, so, d, m, y
        If IsCV() Then CollectTyCV t, ty
        ok = False
        On Error Resume Next
        ok = t.Uniform And (t.Columns.Count = 2)
        On Error GoTo EH
        If Not ok Then
            t.Delete
            Set t = Nothing
        End If
    Else
        m = CStr(Month(Now))
        y = CStr(Year(Now))
    End If
    If t Is Nothing Then
        doc.Range(0, 0).InsertParagraphBefore
        Set t = doc.Tables.Add(doc.Paragraphs(1).Range, 1, 2)
    End If
    If IsCV() And ty.Count = 0 Then ty.Add "..."
    FillHeader doc, t, so, d, m, y, ty
    EndUndo
    Exit Sub
EH:
    EndUndo
    Msg U("L`1ED7i khi l`00E0m l`1EA1i ti`00EAu `0111`1EC1: ") & Err.Description, 16
End Sub

' ================= 4. LAM LAI CHU KY =================
Public Sub LamLaiChuKy()
    Dim doc As Document, t As Table, nn As New Collection, p As Paragraph, s As String
    Dim after As Boolean, r As Range, ok As Boolean
    On Error GoTo EH
    If Not HasDoc() Then Exit Sub
    If Not CheckReady(True) Then Exit Sub
    Set doc = ActiveDocument
    Set t = SigTable(doc)
    BeginUndo U("L`00E0m l`1EA1i ch`1EEF k`00FD")
    If Not t Is Nothing Then
        For Each p In t.Cell(1, 1).Range.Paragraphs
            s = CleanTxt(p.Range.Text)
            If after Then
                If Len(s) > 0 Then nn.Add s
            ElseIf InStr(1, s, U("N`01A1i nh`1EADn"), vbTextCompare) > 0 Then
                after = True
            End If
        Next
        ok = False
        On Error Resume Next
        ok = t.Uniform And (t.Columns.Count = 2)
        On Error GoTo EH
        If Not ok Then
            Set r = t.Range
            r.Collapse wdCollapseStart
            t.Delete
            r.InsertParagraphBefore
            Set t = doc.Tables.Add(r.Paragraphs(1).Range, 1, 2)
        End If
    Else
        If Msg(U("Kh`00F4ng t`00ECm th`1EA5y kh`1ED1i `201CN`01A1i nh`1EADn - ch`1EEF k`00FD`201D.") & vbCr & U("Ch`00E8n kh`1ED1i m`1EDBi ngay sau `0111o`1EA1n `0111ang `0111`1EB7t con tr`1ECF?"), 4 + 32) <> 6 Then
            EndUndo
            Exit Sub
        End If
        Set r = Selection.Paragraphs(1).Range
        r.InsertParagraphAfter
        Set r = r.Next(wdParagraph, 1)
        Set t = doc.Tables.Add(r, 1, 2)
    End If
    If nn.Count = 0 Then DefaultNoiNhan nn
    FillSig doc, t, nn
    EndUndo
    Exit Sub
EH:
    EndUndo
    Msg U("L`1ED7i khi l`00E0m l`1EA1i ch`1EEF k`00FD: ") & Err.Description, 16
End Sub

' ================= 5. CHEN PHU LUC =================
Private Function Roman(ByVal n As Long) As String
    Dim v As Variant, s As Variant, i As Long, out As String
    v = Array(10, 9, 5, 4, 1)
    s = Array("X", "IX", "V", "IV", "I")
    For i = 0 To 4
        Do While n >= v(i)
            out = out & s(i)
            n = n - v(i)
        Loop
    Next
    Roman = out
End Function

Public Sub ChenPhuLuc()
    Dim doc As Document, n As Long, p As Paragraph, r As Range, lbl As String, sz As Single, kt As String
    Dim ke As String, avail As Single
    On Error GoTo EH
    If Not HasDoc() Then Exit Sub
    If Not CheckReady(False) Then Exit Sub
    Set doc = ActiveDocument
    For Each p In doc.Paragraphs
        If StrComp(Left$(CleanTxt(p.Range.Text), 7), U("Ph`1EE5 l`1EE5c"), vbTextCompare) = 0 Then n = n + 1
    Next
    n = n + 1
    If StrComp(PV("PHU_LUC_SO"), "I", vbTextCompare) = 0 Then lbl = Roman(n) Else lbl = Format$(n, "00")
    lbl = U("Ph`1EE5 l`1EE5c ") & lbl
    sz = PNum("CO_CHU", 14)
    BeginUndo U("Ch`00E8n ph`1EE5 l`1EE5c")
    doc.Paragraphs(doc.Paragraphs.Count).Range.InsertParagraphAfter
    Set r = doc.Paragraphs(doc.Paragraphs.Count).Range
    r.Collapse wdCollapseStart
    r.InsertBreak wdPageBreak
    gClaimed = True
    AddP doc, lbl, wdAlignParagraphCenter, sz, True, False, 0, 0, "1", 0
    AddP doc, "...", wdAlignParagraphCenter, sz, True, False, 0, 0, "1", 0
    kt = U("(K`00E8m theo ") & DV(CurLoai(), "TEN") & U(" s`1ED1 ") & KyHieu("...", IsCV()) & U(", ng`00E0y ... th`00E1ng ... n`0103m ") & Year(Now) & U(" c`1EE7a ") & DV(CurCQ(), "TEN_DAY_DU") & ")"
    AddP doc, kt, wdAlignParagraphCenter, sz, False, True, 0, 0, "1", 0
    ke = PV("KIEU_KE_TRICH_YEU")
    If InStr(1, ke, "KENGANG", vbTextCompare) > 0 Then
        Set r = AddP(doc, "", wdAlignParagraphCenter, 2, False, False, 0, 6, "3pt", 0)
        avail = PageTextWidth(doc)
        SetKe r, (avail - CMp(3)) / 2, (avail - CMp(3)) / 2
    ElseIf Len(ke) > 0 Then
        AddP doc, ke, wdAlignParagraphCenter, sz, False, False, 0, 6, "1", 0
    End If
    AddP doc, "", wdAlignParagraphLeft, sz, False, False, 0, 0, "1", 0
    EndUndo
    Exit Sub
EH:
    EndUndo
    Msg U("L`1ED7i khi ch`00E8n ph`1EE5 l`1EE5c: ") & Err.Description, 16
End Sub
