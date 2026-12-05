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
    Msg "Đã xóa " & n & " nhận xét rà soát (bắt đầu bằng [TT]).", 64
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
        "Ban thường vụ", "Ban Thường vụ", _
        "Ban Thường Vụ", "Ban Thường vụ", _
        "Ban chấp hành", "Ban Chấp hành", _
        "Ban Chấp Hành", "Ban Chấp hành", _
        "Đảng Ủy", "Đảng ủy", _
        "Đảng Uỷ", "Đảng ủy", _
        "các Chi bộ", "các chi bộ", _
        "Mặt trận tổ quốc", "Mặt trận Tổ quốc", _
        "Ủy ban kiểm tra", "Ủy ban Kiểm tra")
End Function

Private Function DocNames() As Variant
    DocNames = Array("Nghị quyết", "Quyết định", "Kết luận", "Chỉ thị", "Quy định", "Hướng dẫn", _
        "Công văn", "Kế hoạch", "Thông báo", "Báo cáo", "Tờ trình", "Nghị định", "Thông tư", _
        "Chương trình", "Đề án", "Quy chế")
End Function

Private Function CountNouns() As Variant
    CountNouns = Array("đồng chí", "đảng viên", "chi bộ", "hội nghị", "văn bản", "báo cáo", _
        "hồ sơ", "cơ quan", "đơn vị", "thôn", "tổ chức", "lượt", "người", "cuộc", "lớp", "trường hợp")
End Function

Private Function NoiseWords() As Variant
    NoiseWords = Array("hết sức", "vô cùng", "cực kỳ", "nỗ lực hết mình", "áp lực", "vất vả", _
        "không quản ngại", "rất quan trọng và cấp bách", "đặc biệt xuất sắc")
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
    FindMark doc, Chr(34), False, False, "Ngoặc kép", "dùng ngoặc kép cong “...”.", Chr(34)
    FindMark doc, "'", False, False, "Dấu nháy", "dùng dấu nháy cong ‘...’ hoặc ’ (08h00’).", "'"

    ' 2. Bo dau kieu cu (uy, hoa, khoe...)
    FindMark doc, "([!qQ])u[ỳýỷỹỵ]>", True, True, "Dấu thanh", "đặt dấu kiểu mới: “ủy”, “thủy”, “úy”..."
    FindMark doc, "<U[ỳýỷỹỵ]>", True, True, "Dấu thanh", "viết “Ủy” (không viết “Uỷ”)."
    FindMark doc, "([!Q])U[ỲÝỶỸỴ]>", True, True, "Dấu thanh", "viết “ỦY” (không viết “UỶ”)."
    FindMark doc, "o[àáảãạèéẻẽẹ]>", True, True, "Dấu thanh", "đặt dấu kiểu mới: “hòa”, “khỏe”, “hóa”..."
    FindMark doc, "O[ÀÁẢÃẠÈÉẺẼẸ]>", True, True, "Dấu thanh", "đặt dấu kiểu mới: “HÒA”, “HÓA”..."

    ' 3. Khoang trang
    FindMark doc, "  ", False, False, "Dấu cách", "thừa dấu cách.", "", True
    FindMark doc, " ,", False, False, "Dấu cách", "không để dấu cách trước dấu phẩy."
    FindMark doc, " ;", False, False, "Dấu cách", "không để dấu cách trước dấu chấm phẩy."
    FindMark doc, "( ", False, False, "Dấu cách", "không để dấu cách sau ngoặc mở."
    FindMark doc, " )", False, False, "Dấu cách", "không để dấu cách trước ngoặc đóng."

    ' 4. So, ky hieu viet lien
    FindMark doc, "[Ss]ố [0-9]@ @[-/]", True, True, "Số, ký hiệu", "số và ký hiệu viết liền, không cách (VD “Số 256-CV/ĐU”)."
    FindMark doc, "[Ss]ố: [0-9]@ @[-/]", True, True, "Số, ký hiệu", "số và ký hiệu viết liền, không cách (VD “Số: 15/BC-UBND”)."

    ' 5. Vien dan van ban thieu chu "so"
    a = DocNames()
    For i = LBound(a) To UBound(a)
        FindMark doc, "<" & a(i) & " [0-9]@[-/]", True, False, "Viện dẫn", "thiếu chữ “số” trước số, ký hiệu văn bản."
    Next

    ' 6. Viet hoa
    a = CapPairs()
    For i = LBound(a) To UBound(a) - 1 Step 2
        FindMark doc, CStr(a(i)), False, True, "Viết hoa", "viết “" & a(i + 1) & "”."
    Next

    ' 7. So duoi 10 chua them 0
    If IsYes(PV("KIEM_TRA_SO_0")) Then
        a = CountNouns()
        For i = LBound(a) To UBound(a)
            FindMark doc, "<[1-9] " & a(i) & ">", True, False, "Số lượng", "số dưới 10 viết thêm 0 (VD “06 hội nghị”, “02 đồng chí”)."
        Next
    End If

    ' 8. Van phong cam tinh
    If IsYes(PV("KIEM_TRA_VAN_PHONG")) Then
        a = NoiseWords()
        For i = LBound(a) To UBound(a)
            FindMark doc, CStr(a(i)), False, False, "Văn phong", "từ cảm tính; thay bằng sự việc, số liệu cụ thể."
        Next
    End If

    ' 9. Lap tu
    FindMark doc, "<([! ]@) \1>", True, False, "Lặp từ", "kiểm tra từ bị lặp."

    ' 10. Ket thuc noi dung va noi nhan
    Set sg = SigTable(doc)
    ket = PV("KET_THUC")
    If Not sg Is Nothing Then
        Set r = doc.Range(0, sg.Range.Start)
        If Len(ket) > 0 Then
            For i = r.Paragraphs.Count To 1 Step -1
                t = CleanTxt(r.Paragraphs(i).Range.Text)
                If Len(t) > 0 Then
                    If Right$(t, Len(ket)) <> ket Then AddNX doc, r.Paragraphs(i).Range, "Kết thúc", "nội dung văn bản kết thúc bằng “" & ket & "”."
                    Exit For
                End If
            Next
        End If
        For Each p In sg.Cell(1, 1).Range.Paragraphs
            t = CleanTxt(p.Range.Text)
            If after Then
                If Len(t) > 0 Then lines.Add p.Range
            ElseIf InStr(1, t, "Nơi nhận", vbTextCompare) > 0 Then
                after = True
            End If
        Next
        For i = 1 To lines.Count
            Set r = lines(i)
            t = CleanTxt(r.Text)
            If i < lines.Count Then
                If Right$(t, 1) <> ";" Then AddNX doc, r, "Nơi nhận", "mỗi dòng kết thúc bằng dấu “;”."
            Else
                If Right$(t, 1) <> "." Then AddNX doc, r, "Nơi nhận", "dòng cuối (Lưu) kết thúc bằng dấu “.”."
            End If
            If Left$(t, 1) <> "-" Then AddNX doc, r, "Nơi nhận", "mỗi dòng bắt đầu bằng “- ”."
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
    If nBad > 0 Then s = s & "- Phông chữ: " & nBad & " đoạn không phải " & fn & " (bấm “Định dạng toàn văn bản” để sửa)." & vbCr
    If gTotal = 0 And nBad = 0 Then
        Msg "Không phát hiện lỗi theo các quy tắc rà soát.", 64
    Else
        Msg "Đã đánh dấu " & gTotal & " chỗ cần xem bằng nhận xét (bắt đầu bằng [TT]):" & vbCr & vbCr & s & vbCr & _
            "Một số chỗ (lặp từ, số lượng) có thể không phải lỗi, anh/chị xem lại trước khi sửa." & vbCr & _
            "Bấm “Sửa nhanh” để tự sửa nhóm lỗi an toàn; “Xóa nhận xét” để xóa các nhận xét [TT].", 64
    End If
    Exit Sub
EH:
    Application.ScreenUpdating = True
    Msg "Lỗi khi rà soát: " & Err.Description, 16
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
    oA = "àáảãạ": oE = "èéẻẽẹ": nO = "òóỏõọ": yL = "ỳýỷỹỵ": uL = "ùúủũụ"
    UA = "ÀÁẢÃẠ": UE = "ÈÉẺẼẸ": UO = "ÒÓỎÕỌ": UY = "ỲÝỶỸỴ": UU = "ÙÚỦŨỤ"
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
    If Msg("Sửa nhanh sẽ tự động:" & vbCr & _
        "- Đổi ngoặc kép, dấu nháy thẳng sang cong (phần nội dung);" & vbCr & _
        "- Đổi dấu thanh kiểu cũ sang kiểu mới (uỷ → ủy, hoà → hòa, ...);" & vbCr & _
        "- Bỏ dấu cách thừa (phần nội dung) và dấu cách trước , ; );" & vbCr & _
        "- Viết liền số, ký hiệu (Số 256 -CV → Số 256-CV);" & vbCr & _
        "- Sửa viết hoa thường gặp (Ban thường vụ → Ban Thường vụ, ...)." & vbCr & vbCr & _
        "Có thể hoàn tác bằng Ctrl+Z. Tiếp tục?", 4 + 32) <> 6 Then Exit Sub
    Set doc = ActiveDocument
    Application.ScreenUpdating = False
    BeginUndo "Sửa nhanh"
    nQ = FixQuotes(doc)
    nT = FixTones(doc)
    nS = ReplAll("BODY", doc, "  ", " ", False, False)
    nS = nS + ReplAll("ALL", doc, " ,", ",", False, False)
    nS = nS + ReplAll("ALL", doc, " ;", ";", False, False)
    nS = nS + ReplAll("ALL", doc, "( ", "(", False, False)
    nS = nS + ReplAll("ALL", doc, " )", ")", False, False)
    nK = ReplAll("ALL", doc, "([Ss]ố [0-9]@) @([-/])", "\1\2", True, True)
    nK = nK + ReplAll("ALL", doc, "([Ss]ố: [0-9]@) @([-/])", "\1\2", True, True)
    a = CapPairs()
    For i = LBound(a) To UBound(a) - 1 Step 2
        nC = nC + ReplAll("ALL", doc, CStr(a(i)), CStr(a(i + 1)), False, True)
    Next
    EndUndo
    Application.ScreenUpdating = True
    n = nQ + nT + nS + nK + nC
    Msg "Đã sửa " & n & " chỗ:" & vbCr & _
        "- Ngoặc kép, dấu nháy: " & nQ & vbCr & _
        "- Dấu thanh kiểu cũ: " & nT & vbCr & _
        "- Dấu cách: " & nS & vbCr & _
        "- Số, ký hiệu: " & nK & vbCr & _
        "- Viết hoa: " & nC, 64
    Exit Sub
EH:
    EndUndo
    Application.ScreenUpdating = True
    Msg "Lỗi khi sửa nhanh: " & Err.Description, 16
End Sub
