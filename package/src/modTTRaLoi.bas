Attribute VB_Name = "modTTRaLoi"
' Add-in THE THUC VAN BAN - ra loi quy uoc (danh dau bang nhan xet) va sua nhanh
Option Explicit

Private gCnt As Object
Private gTotal As Long

Private Sub AddNX(doc As Document, r As Range, ByVal cat As String, ByVal note As String)
    On Error Resume Next
    doc.Comments.Add r, "[TT] " & cat & ": " & note
    gTotal = gTotal + 1
    gCnt(cat) = gCnt(cat) + 1
End Sub

Private Function XoaNX(doc As Document) As Long
    Dim i As Long
    For i = doc.Comments.Count To 1 Step -1
        If Left$(doc.Comments(i).Range.Text, 4) = "[TT]" Then
            doc.Comments(i).Delete
            XoaNX = XoaNX + 1
        End If
    Next
End Function

Public Sub XoaNhanXetTT()
    Dim n As Long
    If Not HasDoc() Then Exit Sub
    n = XoaNX(ActiveDocument)
    Msg U("`0110`00E3 x`00F3a ") & n & U(" nh`1EADn x`00E9t r`00E0 so`00E1t (b`1EAFt `0111`1EA7u b`1EB1ng [TT])."), 64
End Sub

Private Sub FindMark(doc As Document, ByVal pat As String, ByVal wild As Boolean, ByVal mcase As Boolean, _
    ByVal cat As String, ByVal note As String, Optional ByVal exact As String = "", Optional ByVal bodyOnly As Boolean = False)
    Dim r As Range, n As Long
    On Error GoTo EH
    If bodyOnly Then Set r = BodyRange(doc) Else Set r = doc.Content
    With r.Find
        .ClearFormatting
        .Text = pat
        .Replacement.Text = ""
        .Forward = True
        .Wrap = wdFindStop
        .Format = False
        .MatchCase = mcase
        .MatchWholeWord = False
        .MatchWildcards = wild
        .MatchSoundsLike = False
        .MatchAllWordForms = False
    End With
    Do While r.Find.Execute
        If Len(exact) = 0 Or r.Text = exact Then AddNX doc, r, cat, note
        r.Collapse wdCollapseEnd
        n = n + 1
        If n > 500 Then Exit Do
    Loop
EH:
End Sub

Private Function ReplAll(rngFn As String, doc As Document, ByVal f As String, ByVal rp As String, _
    ByVal wild As Boolean, ByVal mcase As Boolean) As Long
    Dim r As Range, n As Long
    On Error GoTo EH
    Do
        If rngFn = "BODY" Then Set r = BodyRange(doc) Else Set r = doc.Content
        With r.Find
            .ClearFormatting
            .Replacement.ClearFormatting
            .Text = f
            .Replacement.Text = rp
            .Forward = True
            .Wrap = wdFindStop
            .Format = False
            .MatchCase = mcase
            .MatchWholeWord = False
            .MatchWildcards = wild
            .MatchSoundsLike = False
            .MatchAllWordForms = False
        End With
        If Not r.Find.Execute(Replace:=wdReplaceOne) Then Exit Do
        n = n + 1
        If n > 3000 Then Exit Do
    Loop
EH:
    ReplAll = n
End Function

' ---------- Danh sach dung chung ----------
Private Function CapPairs() As Variant
    CapPairs = Array( _
        U("Ban th`01B0`1EDDng v`1EE5"), U("Ban Th`01B0`1EDDng v`1EE5"), _
        U("Ban Th`01B0`1EDDng V`1EE5"), U("Ban Th`01B0`1EDDng v`1EE5"), _
        U("Ban ch`1EA5p h`00E0nh"), U("Ban Ch`1EA5p h`00E0nh"), _
        U("Ban Ch`1EA5p H`00E0nh"), U("Ban Ch`1EA5p h`00E0nh"), _
        U("`0110`1EA3ng `1EE6y"), U("`0110`1EA3ng `1EE7y"), _
        U("`0110`1EA3ng U`1EF7"), U("`0110`1EA3ng `1EE7y"), _
        U("c`00E1c Chi b`1ED9"), U("c`00E1c chi b`1ED9"), _
        U("M`1EB7t tr`1EADn t`1ED5 qu`1ED1c"), U("M`1EB7t tr`1EADn T`1ED5 qu`1ED1c"), _
        U("`1EE6y ban ki`1EC3m tra"), U("`1EE6y ban Ki`1EC3m tra"))
End Function

Private Function DocNames() As Variant
    DocNames = Array(U("Ngh`1ECB quy`1EBFt"), U("Quy`1EBFt `0111`1ECBnh"), U("K`1EBFt lu`1EADn"), U("Ch`1EC9 th`1ECB"), U("Quy `0111`1ECBnh"), U("H`01B0`1EDBng d`1EABn"), _
        U("C`00F4ng v`0103n"), U("K`1EBF ho`1EA1ch"), U("Th`00F4ng b`00E1o"), U("B`00E1o c`00E1o"), U("T`1EDD tr`00ECnh"), U("Ngh`1ECB `0111`1ECBnh"), U("Th`00F4ng t`01B0"), _
        U("Ch`01B0`01A1ng tr`00ECnh"), U("`0110`1EC1 `00E1n"), U("Quy ch`1EBF"))
End Function

Private Function CountNouns() As Variant
    CountNouns = Array(U("`0111`1ED3ng ch`00ED"), U("`0111`1EA3ng vi`00EAn"), U("chi b`1ED9"), U("h`1ED9i ngh`1ECB"), U("v`0103n b`1EA3n"), U("b`00E1o c`00E1o"), _
        U("h`1ED3 s`01A1"), U("c`01A1 quan"), U("`0111`01A1n v`1ECB"), U("th`00F4n"), U("t`1ED5 ch`1EE9c"), U("l`01B0`1EE3t"), U("ng`01B0`1EDDi"), U("cu`1ED9c"), U("l`1EDBp"), U("tr`01B0`1EDDng h`1EE3p"))
End Function

Private Function NoiseWords() As Variant
    NoiseWords = Array(U("h`1EBFt s`1EE9c"), U("v`00F4 c`00F9ng"), U("c`1EF1c k`1EF3"), U("n`1ED7 l`1EF1c h`1EBFt m`00ECnh"), U("`00E1p l`1EF1c"), U("v`1EA5t v`1EA3"), _
        U("kh`00F4ng qu`1EA3n ng`1EA1i"), U("r`1EA5t quan tr`1ECDng v`00E0 c`1EA5p b`00E1ch"), U("`0111`1EB7c bi`1EC7t xu`1EA5t s`1EAFc"))
End Function

' ================= RA LOI =================
Public Sub RaLoi()
    Dim doc As Document, k As Variant, s As String, i As Long, a As Variant, sg As Table
    Dim r As Range, t As String, p As Paragraph, after As Boolean, lines As New Collection, nBad As Long
    Dim ket As String, fn As String
    On Error GoTo EH
    If Not HasDoc() Then Exit Sub
    If Not CheckReady(False) Then Exit Sub
    Set doc = ActiveDocument
    Set gCnt = NewDict()
    gTotal = 0
    Application.ScreenUpdating = False
    XoaNX doc

    ' 1. Ngoac kep, nhay thang
    FindMark doc, Chr(34), False, False, U("Ngo`1EB7c k`00E9p"), U("d`00F9ng ngo`1EB7c k`00E9p cong `201C...`201D."), Chr(34)
    FindMark doc, "'", False, False, U("D`1EA5u nh`00E1y"), U("d`00F9ng d`1EA5u nh`00E1y cong `2018...`2019 ho`1EB7c `2019 (08h00`2019)."), "'"

    ' 2. Bo dau kieu cu (uy, hoa, khoe...)
    FindMark doc, U("([!qQ])u[`1EF3`00FD`1EF7`1EF9`1EF5]>"), True, True, U("D`1EA5u thanh"), U("`0111`1EB7t d`1EA5u ki`1EC3u m`1EDBi: `201C`1EE7y`201D, `201Cth`1EE7y`201D, `201C`00FAy`201D...")
    FindMark doc, U("<U[`1EF3`00FD`1EF7`1EF9`1EF5]>"), True, True, U("D`1EA5u thanh"), U("vi`1EBFt `201C`1EE6y`201D (kh`00F4ng vi`1EBFt `201CU`1EF7`201D).")
    FindMark doc, U("([!Q])U[`1EF2`00DD`1EF6`1EF8`1EF4]>"), True, True, U("D`1EA5u thanh"), U("vi`1EBFt `201C`1EE6Y`201D (kh`00F4ng vi`1EBFt `201CU`1EF6`201D).")
    FindMark doc, U("o[`00E0`00E1`1EA3`00E3`1EA1`00E8`00E9`1EBB`1EBD`1EB9]>"), True, True, U("D`1EA5u thanh"), U("`0111`1EB7t d`1EA5u ki`1EC3u m`1EDBi: `201Ch`00F2a`201D, `201Ckh`1ECFe`201D, `201Ch`00F3a`201D...")
    FindMark doc, U("O[`00C0`00C1`1EA2`00C3`1EA0`00C8`00C9`1EBA`1EBC`1EB8]>"), True, True, U("D`1EA5u thanh"), U("`0111`1EB7t d`1EA5u ki`1EC3u m`1EDBi: `201CH`00D2A`201D, `201CH`00D3A`201D...")

    ' 3. Khoang trang
    FindMark doc, "  ", False, False, U("D`1EA5u c`00E1ch"), U("th`1EEBa d`1EA5u c`00E1ch."), "", True
    FindMark doc, " ,", False, False, U("D`1EA5u c`00E1ch"), U("kh`00F4ng `0111`1EC3 d`1EA5u c`00E1ch tr`01B0`1EDBc d`1EA5u ph`1EA9y.")
    FindMark doc, " ;", False, False, U("D`1EA5u c`00E1ch"), U("kh`00F4ng `0111`1EC3 d`1EA5u c`00E1ch tr`01B0`1EDBc d`1EA5u ch`1EA5m ph`1EA9y.")
    FindMark doc, "( ", False, False, U("D`1EA5u c`00E1ch"), U("kh`00F4ng `0111`1EC3 d`1EA5u c`00E1ch sau ngo`1EB7c m`1EDF.")
    FindMark doc, " )", False, False, U("D`1EA5u c`00E1ch"), U("kh`00F4ng `0111`1EC3 d`1EA5u c`00E1ch tr`01B0`1EDBc ngo`1EB7c `0111`00F3ng.")

    ' 4. So, ky hieu viet lien
    FindMark doc, U("[Ss]`1ED1 [0-9]@ @[-/]"), True, True, U("S`1ED1, k`00FD hi`1EC7u"), U("s`1ED1 v`00E0 k`00FD hi`1EC7u vi`1EBFt li`1EC1n, kh`00F4ng c`00E1ch (VD `201CS`1ED1 256-CV/`0110U`201D).")
    FindMark doc, U("[Ss]`1ED1: [0-9]@ @[-/]"), True, True, U("S`1ED1, k`00FD hi`1EC7u"), U("s`1ED1 v`00E0 k`00FD hi`1EC7u vi`1EBFt li`1EC1n, kh`00F4ng c`00E1ch (VD `201CS`1ED1: 15/BC-UBND`201D).")

    ' 5. Vien dan van ban thieu chu "so"
    a = DocNames()
    For i = LBound(a) To UBound(a)
        FindMark doc, "<" & a(i) & " [0-9]@[-/]", True, False, U("Vi`1EC7n d`1EABn"), U("thi`1EBFu ch`1EEF `201Cs`1ED1`201D tr`01B0`1EDBc s`1ED1, k`00FD hi`1EC7u v`0103n b`1EA3n.")
    Next

    ' 6. Viet hoa
    a = CapPairs()
    For i = LBound(a) To UBound(a) - 1 Step 2
        FindMark doc, CStr(a(i)), False, True, U("Vi`1EBFt hoa"), U("vi`1EBFt `201C") & a(i + 1) & U("`201D.")
    Next

    ' 7. So duoi 10 chua them 0
    If IsYes(PV("KIEM_TRA_SO_0")) Then
        a = CountNouns()
        For i = LBound(a) To UBound(a)
            FindMark doc, "<[1-9] " & a(i) & ">", True, False, U("S`1ED1 l`01B0`1EE3ng"), U("s`1ED1 d`01B0`1EDBi 10 vi`1EBFt th`00EAm 0 (VD `201C06 h`1ED9i ngh`1ECB`201D, `201C02 `0111`1ED3ng ch`00ED`201D).")
        Next
    End If

    ' 8. Van phong cam tinh
    If IsYes(PV("KIEM_TRA_VAN_PHONG")) Then
        a = NoiseWords()
        For i = LBound(a) To UBound(a)
            FindMark doc, CStr(a(i)), False, False, U("V`0103n phong"), U("t`1EEB c`1EA3m t`00EDnh; thay b`1EB1ng s`1EF1 vi`1EC7c, s`1ED1 li`1EC7u c`1EE5 th`1EC3.")
        Next
    End If

    ' 9. Lap tu
    FindMark doc, "<([! ]@) \1>", True, False, U("L`1EB7p t`1EEB"), U("ki`1EC3m tra t`1EEB b`1ECB l`1EB7p.")

    ' 10. Ket thuc noi dung va noi nhan
    Set sg = SigTable(doc)
    ket = PV("KET_THUC")
    If Not sg Is Nothing Then
        Set r = doc.Range(0, sg.Range.Start)
        If Len(ket) > 0 Then
            For i = r.Paragraphs.Count To 1 Step -1
                t = CleanTxt(r.Paragraphs(i).Range.Text)
                If Len(t) > 0 Then
                    If Right$(t, Len(ket)) <> ket Then AddNX doc, r.Paragraphs(i).Range, U("K`1EBFt th`00FAc"), U("n`1ED9i dung v`0103n b`1EA3n k`1EBFt th`00FAc b`1EB1ng `201C") & ket & U("`201D.")
                    Exit For
                End If
            Next
        End If
        For Each p In sg.Cell(1, 1).Range.Paragraphs
            t = CleanTxt(p.Range.Text)
            If after Then
                If Len(t) > 0 Then lines.Add p.Range
            ElseIf InStr(1, t, U("N`01A1i nh`1EADn"), vbTextCompare) > 0 Then
                after = True
            End If
        Next
        For i = 1 To lines.Count
            Set r = lines(i)
            t = CleanTxt(r.Text)
            If i < lines.Count Then
                If Right$(t, 1) <> ";" Then AddNX doc, r, U("N`01A1i nh`1EADn"), U("m`1ED7i d`00F2ng k`1EBFt th`00FAc b`1EB1ng d`1EA5u `201C;`201D.")
            Else
                If Right$(t, 1) <> "." Then AddNX doc, r, U("N`01A1i nh`1EADn"), U("d`00F2ng cu`1ED1i (L`01B0u) k`1EBFt th`00FAc b`1EB1ng d`1EA5u `201C.`201D.")
            End If
            If Left$(t, 1) <> "-" Then AddNX doc, r, U("N`01A1i nh`1EADn"), U("m`1ED7i d`00F2ng b`1EAFt `0111`1EA7u b`1EB1ng `201C- `201D.")
        Next
    End If

    ' 11. Phong chu
    fn = FontName()
    For Each p In doc.Paragraphs
        If Len(CleanTxt(p.Range.Text)) > 0 Then
            If p.Range.Font.Name <> fn Then nBad = nBad + 1
        End If
    Next

    Application.ScreenUpdating = True
    s = ""
    For Each k In gCnt.Keys
        s = s & "- " & k & ": " & gCnt(k) & vbCr
    Next
    If nBad > 0 Then s = s & U("- Ph`00F4ng ch`1EEF: ") & nBad & U(" `0111o`1EA1n kh`00F4ng ph`1EA3i ") & fn & U(" (b`1EA5m `201C`0110`1ECBnh d`1EA1ng to`00E0n v`0103n b`1EA3n`201D `0111`1EC3 s`1EEDa).") & vbCr
    If gTotal = 0 And nBad = 0 Then
        Msg U("Kh`00F4ng ph`00E1t hi`1EC7n l`1ED7i theo c`00E1c quy t`1EAFc r`00E0 so`00E1t."), 64
    Else
        Msg U("`0110`00E3 `0111`00E1nh d`1EA5u ") & gTotal & U(" ch`1ED7 c`1EA7n xem b`1EB1ng nh`1EADn x`00E9t (b`1EAFt `0111`1EA7u b`1EB1ng [TT]):") & vbCr & vbCr & s & vbCr & _
            U("M`1ED9t s`1ED1 ch`1ED7 (l`1EB7p t`1EEB, s`1ED1 l`01B0`1EE3ng) c`00F3 th`1EC3 kh`00F4ng ph`1EA3i l`1ED7i, anh/ch`1ECB xem l`1EA1i tr`01B0`1EDBc khi s`1EEDa.") & vbCr & _
            U("B`1EA5m `201CS`1EEDa nhanh`201D `0111`1EC3 t`1EF1 s`1EEDa nh`00F3m l`1ED7i an to`00E0n; `201CX`00F3a nh`1EADn x`00E9t`201D `0111`1EC3 x`00F3a c`00E1c nh`1EADn x`00E9t [TT]."), 64
    End If
    Exit Sub
EH:
    Application.ScreenUpdating = True
    Msg U("L`1ED7i khi r`00E0 so`00E1t: ") & Err.Description, 16
End Sub

' ================= SUA NHANH =================
Private Function FixQuotes(doc As Document) As Long
    Dim r As Range, prev As String, n As Long, q As Variant, op As String, cl As String, opens As String
    opens = " (" & vbCr & vbTab & Chr(11) & ChrW(160) & "[{-/" & ChrW(8211) & ChrW(8212) & Chr(7)
    For Each q In Array(34, 39)
        If q = 34 Then
            op = ChrW(8220): cl = ChrW(8221)
        Else
            op = ChrW(8216): cl = ChrW(8217)
        End If
        Set r = BodyRange(doc)
        With r.Find
            .ClearFormatting
            .Text = Chr(q)
            .MatchWildcards = False
            .Forward = True
            .Wrap = wdFindStop
            .Format = False
            .MatchCase = False
        End With
        Do While r.Find.Execute
            If AscW(r.Text) = q Then
                If r.Start = 0 Then prev = " " Else prev = doc.Range(r.Start - 1, r.Start).Text
                If Len(prev) = 0 Then prev = " "
                If InStr(opens, prev) > 0 Then r.Text = op Else r.Text = cl
                n = n + 1
            End If
            r.Collapse wdCollapseEnd
            If n > 3000 Then Exit Do
        Loop
    Next
    FixQuotes = n
End Function

Private Function FixTones(doc As Document) As Long
    Dim n As Long, k As Long
    Dim oA As String, oE As String, nO As String, yL As String, uL As String
    Dim UA As String, UE As String, UO As String, UY As String, UU As String
    oA = U("`00E0`00E1`1EA3`00E3`1EA1"): oE = U("`00E8`00E9`1EBB`1EBD`1EB9"): nO = U("`00F2`00F3`1ECF`00F5`1ECD"): yL = U("`1EF3`00FD`1EF7`1EF9`1EF5"): uL = U("`00F9`00FA`1EE7`0169`1EE5")
    UA = U("`00C0`00C1`1EA2`00C3`1EA0"): UE = U("`00C8`00C9`1EBA`1EBC`1EB8"): UO = U("`00D2`00D3`1ECE`00D5`1ECC"): UY = U("`1EF2`00DD`1EF6`1EF8`1EF4"): UU = U("`00D9`00DA`1EE6`0168`1EE4")
    For k = 1 To 5
        n = n + ReplAll("ALL", doc, "o" & Mid$(oA, k, 1) & ">", Mid$(nO, k, 1) & "a", True, True)
        n = n + ReplAll("ALL", doc, "o" & Mid$(oE, k, 1) & ">", Mid$(nO, k, 1) & "e", True, True)
        n = n + ReplAll("ALL", doc, "O" & Mid$(UA, k, 1) & ">", Mid$(UO, k, 1) & "A", True, True)
        n = n + ReplAll("ALL", doc, "O" & Mid$(UE, k, 1) & ">", Mid$(UO, k, 1) & "E", True, True)
        n = n + ReplAll("ALL", doc, "([!qQ])u" & Mid$(yL, k, 1) & ">", "\1" & Mid$(uL, k, 1) & "y", True, True)
        n = n + ReplAll("ALL", doc, "<U" & Mid$(yL, k, 1) & ">", Mid$(UU, k, 1) & "y", True, True)
        n = n + ReplAll("ALL", doc, "([!Q])U" & Mid$(UY, k, 1) & ">", "\1" & Mid$(UU, k, 1) & "Y", True, True)
    Next
    FixTones = n
End Function

Public Sub SuaNhanh()
    Dim doc As Document, n As Long, a As Variant, i As Long, nQ As Long, nT As Long, nS As Long, nC As Long, nK As Long
    On Error GoTo EH
    If Not HasDoc() Then Exit Sub
    If Not CheckReady(False) Then Exit Sub
    If Msg(U("S`1EEDa nhanh s`1EBD t`1EF1 `0111`1ED9ng:") & vbCr & _
        U("- `0110`1ED5i ngo`1EB7c k`00E9p, d`1EA5u nh`00E1y th`1EB3ng sang cong (ph`1EA7n n`1ED9i dung);") & vbCr & _
        U("- `0110`1ED5i d`1EA5u thanh ki`1EC3u c`0169 sang ki`1EC3u m`1EDBi (u`1EF7 `2192 `1EE7y, ho`00E0 `2192 h`00F2a, ...);") & vbCr & _
        U("- B`1ECF d`1EA5u c`00E1ch th`1EEBa (ph`1EA7n n`1ED9i dung) v`00E0 d`1EA5u c`00E1ch tr`01B0`1EDBc , ; );") & vbCr & _
        U("- Vi`1EBFt li`1EC1n s`1ED1, k`00FD hi`1EC7u (S`1ED1 256 -CV `2192 S`1ED1 256-CV);") & vbCr & _
        U("- S`1EEDa vi`1EBFt hoa th`01B0`1EDDng g`1EB7p (Ban th`01B0`1EDDng v`1EE5 `2192 Ban Th`01B0`1EDDng v`1EE5, ...).") & vbCr & vbCr & _
        U("C`00F3 th`1EC3 ho`00E0n t`00E1c b`1EB1ng Ctrl+Z. Ti`1EBFp t`1EE5c?"), 4 + 32) <> 6 Then Exit Sub
    Set doc = ActiveDocument
    Application.ScreenUpdating = False
    BeginUndo U("S`1EEDa nhanh")
    nQ = FixQuotes(doc)
    nT = FixTones(doc)
    nS = ReplAll("BODY", doc, "  ", " ", False, False)
    nS = nS + ReplAll("ALL", doc, " ,", ",", False, False)
    nS = nS + ReplAll("ALL", doc, " ;", ";", False, False)
    nS = nS + ReplAll("ALL", doc, "( ", "(", False, False)
    nS = nS + ReplAll("ALL", doc, " )", ")", False, False)
    nK = ReplAll("ALL", doc, U("([Ss]`1ED1 [0-9]@) @([-/])"), "\1\2", True, True)
    nK = nK + ReplAll("ALL", doc, U("([Ss]`1ED1: [0-9]@) @([-/])"), "\1\2", True, True)
    a = CapPairs()
    For i = LBound(a) To UBound(a) - 1 Step 2
        nC = nC + ReplAll("ALL", doc, CStr(a(i)), CStr(a(i + 1)), False, True)
    Next
    EndUndo
    Application.ScreenUpdating = True
    n = nQ + nT + nS + nK + nC
    Msg U("`0110`00E3 s`1EEDa ") & n & U(" ch`1ED7:") & vbCr & _
        U("- Ngo`1EB7c k`00E9p, d`1EA5u nh`00E1y: ") & nQ & vbCr & _
        U("- D`1EA5u thanh ki`1EC3u c`0169: ") & nT & vbCr & _
        U("- D`1EA5u c`00E1ch: ") & nS & vbCr & _
        U("- S`1ED1, k`00FD hi`1EC7u: ") & nK & vbCr & _
        U("- Vi`1EBFt hoa: ") & nC, 64
    Exit Sub
EH:
    EndUndo
    Application.ScreenUpdating = True
    Msg U("L`1ED7i khi s`1EEDa nhanh: ") & Err.Description, 16
End Sub
