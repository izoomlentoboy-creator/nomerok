Option Explicit
' Чтение и правка документа.

Public Const KEEP As Long = 240     ' сколько знаков источника запоминаем

Public Type TStory
    HN As Long          ' скрытые участки: коды полей и их границы
    HS() As Long
    HE() As Long
    FN As Long          ' перекрёстные ссылки (поля REF)
    FS() As Long
    FE() As Long
    FCode() As String
    FMark() As String
End Type

Public Type TEntry
    P As Long
    Printed As Long
    Tok As String
    At As Long
    Text As String
    Target As Long
    Marks As String
End Type

Public Type TCite
    P As Long
    Story As Long
    At As Long
    Raw As String
    G As TGroup
    Live As Boolean
    Broken As Boolean
    Doubt As Boolean
    Ctx As String
    Code As String
End Type

Public Type TEdit
    Story As Long
    P As Long
    At As Long
    Old As String
    Want As String
    IsCite As Boolean
    Live As Boolean
    Same As Boolean
    Marks As String
    Code As String
    Pos As Long
    PosEnd As Long
End Type

Public PT() As String, PS() As Long, PK() As Long, NP As Long, NM As Long
Public St(1 To 3) As TStory
Public En() As TEntry, NE As Long, Mode As String
Public Em() As Long, NEm As Long
Public Ci() As TCite, NC As Long
Public Ed() As TEdit, NEd As Long
Public RgHead As Long, RgA As Long, RgB As Long, RgFrom As Long, RgTo As Long
Public Manager As String
Private PE() As Long, PL() As Long    ' конец абзаца и сколько знаков в нём отдал Word
Private DN As Long, DS() As Long, DE() As Long    ' вычеркнутое в режиме исправлений, которого Word не отдаёт в тексте
Private LV() As Long, LL() As Boolean, LS() As String, LX() As Boolean   ' уровень, список, номер, вычеркнут

' ---------- Чтение ----------

Public Sub ReadDoc(ByVal d As Document)
    Dim k As Long, blank As TStory
    NP = 0
    Manager = ""
    ReDim PT(1 To 2000): ReDim PS(1 To 2000): ReDim PK(1 To 2000): ReDim PE(1 To 2000): ReDim PL(1 To 2000)
    For k = 1 To 3
        St(k) = blank
    Next
    DN = 0
    ReadStory d.Content, 1
    NM = NP
    If d.Footnotes.Count > 0 Then ReadStory d.StoryRanges(2), 2
    If d.Endnotes.Count > 0 Then ReadStory d.StoryRanges(3), 3
End Sub

Private Sub ReadStory(ByVal whole As Range, ByVal k As Long)
    Dim p As Paragraph, r As Range, t As String, n As Long, c As Long, first As Long
    first = NP + 1
    For Each p In whole.Paragraphs
        Set r = p.Range
        t = r.Text
        n = Len(t)
        Do While n > 0
            c = AscW(Mid$(t, n, 1))
            If c <> 13 And c <> 7 And c <> 12 Then Exit Do
            n = n - 1
        Loop
        NP = NP + 1
        If NP > UBound(PT) Then
            ReDim Preserve PT(1 To NP * 2): ReDim Preserve PS(1 To NP * 2): ReDim Preserve PK(1 To NP * 2)
            ReDim Preserve PE(1 To NP * 2): ReDim Preserve PL(1 To NP * 2)
        End If
        PT(NP) = Left$(t, n)
        PS(NP) = r.Start
        PK(NP) = k
        PE(NP) = r.End
        PL(NP) = Len(t)
    Next
    ReadFields whole, k
    SortHidden St(k)
    ReadStruck whole, k, first
    SortHidden St(k)
End Sub

Private Sub ReadFields(ByVal whole As Range, ByVal k As Long)
    Dim f As Field, n As Long, a As Long, b As Long, e As Long, c As String, m As String
    n = whole.Fields.Count
    If n = 0 Then Exit Sub
    With St(k)
        ReDim .FS(1 To n): ReDim .FE(1 To n): ReDim .FCode(1 To n): ReDim .FMark(1 To n)
        For Each f In whole.Fields
            c = f.Code.Text
            a = f.Code.Start - 1
            e = f.Code.End
            b = 0
            On Error Resume Next
            b = f.Result.Start
            If Err.Number = 0 Then e = f.Result.End Else b = 0
            On Error GoTo 0
            If b > a Then
                AddHidden St(k), a, b
                AddHidden St(k), e, e + 1
                m = RefMark(c)
                If m <> "" Then
                    .FN = .FN + 1
                    .FS(.FN) = b: .FE(.FN) = e: .FCode(.FN) = c: .FMark(.FN) = m
                End If
            Else
                AddHidden St(k), a, e + 1
            End If
            If Manager = "" Then Manager = ManagerOf(c)
        Next
    End With
End Sub

' Новый Word склеивает вычеркнутый абзац со следующим и не показывает вычеркнутое в тексте,
' хотя место в счёте знаков оно занимает. Старый отдаёт вычеркнутое вместе с остальным.
' Как поступил этот, видно по длине абзаца
Private Sub ReadStruck(ByVal whole As Range, ByVal k As Long, ByVal first As Long)
    Dim rv As Revision, a() As Long, b() As Long, n As Long, i As Long, j As Long, x As Long, y As Long, sum As Long, hid As Long
    n = whole.Revisions.Count
    If n = 0 Then Exit Sub
    ReDim a(1 To n + 1): ReDim b(1 To n + 1)
    n = 0
    For Each rv In whole.Revisions
        If rv.Type = 2 Then
            If n = UBound(a) Then ReDim Preserve a(1 To n * 2): ReDim Preserve b(1 To n * 2)
            n = n + 1
            a(n) = rv.Range.Start: b(n) = rv.Range.End
        End If
    Next
    If n = 0 Then Exit Sub
    If k = 1 Then ReDim DS(1 To n * 2): ReDim DE(1 To n * 2)
    hid = St(k).HN
    j = 1
    For i = first To NP
        Do While j <= n
            If b(j) > PS(i) Then Exit Do
            j = j + 1
        Loop
        If j > n Then Exit For
        If a(j) < PE(i) Then
            sum = Overlap(a, b, j, n, PS(i), PE(i))
            If (PE(i) - PS(i) - PL(i) - Overlap(St(k).HS, St(k).HE, 1, hid, PS(i), PE(i))) * 2 > sum Then
                For x = j To n
                    If a(x) >= PE(i) Then Exit For
                    y = a(x): If y < PS(i) Then y = PS(i)
                    sum = b(x): If sum > PE(i) Then sum = PE(i)
                    AddHidden St(k), y, sum
                    If k = 1 Then
                        DN = DN + 1
                        If DN > UBound(DS) Then ReDim Preserve DS(1 To DN * 2): ReDim Preserve DE(1 To DN * 2)
                        DS(DN) = y: DE(DN) = sum
                    End If
                Next
            End If
        End If
    Next
End Sub

' Сколько знаков между x и y занимают участки
Private Function Overlap(ByRef a() As Long, ByRef b() As Long, ByVal i As Long, ByVal n As Long, ByVal x As Long, ByVal y As Long) As Long
    Dim p As Long, q As Long
    Do While i <= n
        If a(i) >= y Then Exit Do
        p = a(i): If p < x Then p = x
        q = b(i): If q > y Then q = y
        If q > p Then Overlap = Overlap + q - p: x = q
        i = i + 1
    Loop
End Function

Private Function InStruck(ByVal a As Long, ByVal b As Long) As Boolean
    Dim i As Long
    For i = 1 To DN
        If a >= DS(i) And a < DE(i) And b <= DE(i) Then InStruck = True: Exit Function
    Next
End Function

' границы вложенных полей идут не по порядку
Private Sub SortHidden(ByRef s As TStory)
    Dim i As Long, j As Long, x As Long, y As Long
    For i = 2 To s.HN
        x = s.HS(i): y = s.HE(i): j = i - 1
        Do While j > 0
            If s.HS(j) <= x Then Exit Do
            s.HS(j + 1) = s.HS(j): s.HE(j + 1) = s.HE(j): j = j - 1
        Loop
        s.HS(j + 1) = x: s.HE(j + 1) = y
    Next
End Sub

Private Sub AddHidden(ByRef s As TStory, ByVal a As Long, ByVal b As Long)
    s.HN = s.HN + 1
    If s.HN = 1 Then
        ReDim s.HS(1 To 64): ReDim s.HE(1 To 64)
    ElseIf s.HN > UBound(s.HS) Then
        ReDim Preserve s.HS(1 To s.HN * 2): ReDim Preserve s.HE(1 To s.HN * 2)
    End If
    s.HS(s.HN) = a
    s.HE(s.HN) = b
End Sub

Private Function ManagerOf(ByRef c As String) As String
    If InStr(c, "ZOTERO_ITEM") > 0 Then
        ManagerOf = "Zotero"
    ElseIf InStr(c, "CSL_CITATION") > 0 Then
        ManagerOf = "Mendeley"
    ElseIf InStr(c, "EN.CITE") > 0 Then
        ManagerOf = "EndNote"
    ElseIf Left$(LTrim$(c), 9) = "CITATION " Then
        ManagerOf = "Word"
    End If
End Function

' « REF Lit5 \n \h » → Lit5
Public Function RefMark(ByRef c As String) As String
    Dim s As String, i As Long
    s = LTrim$(c)
    If UCase$(Left$(s, 4)) <> "REF " Then Exit Function
    s = LTrim$(Mid$(s, 5))
    If Left$(s, 1) = """" Then s = Mid$(s, 2)
    For i = 1 To Len(s)
        If Mid$(s, i, 1) = " " Or Mid$(s, i, 1) = """" Then Exit For
    Next
    RefMark = Left$(s, i - 1)
End Function

' Место в документе для видимого знака номер off в абзаце, который начинается в start
Public Function DocPos(ByVal k As Long, ByVal start As Long, ByVal off As Long) As Long
    Dim i As Long, a As Long, b As Long, left0 As Long, pos As Long
    pos = start
    left0 = off - 1
    With St(k)
        a = 1: b = .HN + 1
        Do While a < b
            i = (a + b) \ 2
            If .HS(i) < start Then a = i + 1 Else b = i
        Loop
        i = a
        Do
            Do While i <= .HN
                If .HS(i) > pos Then Exit Do
                If .HE(i) > pos Then pos = .HE(i)
                i = i + 1
            Loop
            If i > .HN Then Exit Do
            If .HS(i) - pos > left0 Then Exit Do
            left0 = left0 - (.HS(i) - pos)
            pos = .HS(i)
        Loop
    End With
    DocPos = pos + left0
End Function

Private Function FieldAt(ByVal k As Long, ByVal pos As Long) As Long
    Dim a As Long, b As Long, m As Long, i As Long
    With St(k)
        a = 1: b = .FN + 1
        Do While a < b
            m = (a + b) \ 2
            If .FS(m) <= pos Then a = m + 1 Else b = m
        Loop
        For i = a - 1 To a - 4 Step -1
            If i < 1 Then Exit For
            If pos < .FE(i) Then FieldAt = i: Exit Function
        Next
    End With
End Function

' ---------- Список литературы ----------

Private Function Level(ByVal p As Paragraph) As Long
    Level = p.OutlineLevel
    If Level > 9 Then Level = 0
End Function

Private Function IsToc(ByVal p As Paragraph) As Boolean
    Dim s As String
    On Error Resume Next
    s = Low(p.Style)
    IsToc = Left$(s, 3) = "toc" Or Left$(s, 10) = "оглавление"
End Function

Public Function FindRegion(ByVal d As Document) As Boolean
    Dim i As Long, p As Paragraph
    ReDim LV(1 To NM + 1): ReDim LL(1 To NM + 1): ReDim LS(1 To NM + 1): ReDim LX(1 To NM + 1)
    For i = NM To 1 Step -1
        If IsBibHead(PT(i)) Then
            Set p = d.Range(PS(i), PS(i)).Paragraphs(1)
            If Not IsToc(p) Then
                If p.Range.ListFormat.ListType = 0 Or Level(p) > 0 Then
                    If ReadRegion(d, i, Level(p)) Then FindRegion = True: Exit Function
                End If
            End If
        End If
    Next
    FindRegion = FindByShape(d)
End Function

Private Function ReadRegion(ByVal d As Document, ByVal h As Long, ByVal own As Long) As Boolean
    Dim p As Paragraph, i As Long, hits As Long, last As Long, t As String, n As Long, at As Long, tok As String, body As Long, lead As Boolean, over As Boolean
    If h >= NM Then Exit Function
    i = h
    For Each p In d.Range(PS(h + 1), d.Content.End).Paragraphs
        i = i + 1
        If i > NM Then over = True: Exit For
        t = PT(i)
        LV(i) = Level(p)
        LL(i) = p.Range.ListFormat.ListType <> 0
        LS(i) = ""
        LX(i) = False
        If LL(i) Then LS(i) = p.Range.ListFormat.ListString
        If Not IsBlank(t) Then
            If IsAfterBib(t) Then over = True: Exit For
            If LV(i) > 0 And (own > 0 Or Not LL(i)) Then
                If own > 0 Then
                    If LV(i) <= own Then over = True: Exit For
                ElseIf Not IsSubHead(t) Then
                    over = True
                    Exit For
                End If
            End If
            lead = LeadNumber(t, last, n, at, tok, body)
            If lead Then last = n
            If hits < 2 Then If LL(i) Or lead Or LooksLikeSource(t) Then hits = hits + 1
        End If
    Next
    If hits < 2 Then Exit Function
    If Not over Then i = NM + 1
    SetRegion d, h, h + 1, i
    ReadRegion = True
End Function

Private Sub SetRegion(ByVal d As Document, ByVal h As Long, ByVal a As Long, ByVal b As Long)
    Dim rv As Revision, i As Long
    RgHead = h: RgA = a: RgB = b
    RgFrom = PS(a)
    If b > NM Then RgTo = d.Content.End Else RgTo = PS(b)
    ' Источник, удалённый в режиме исправлений, ещё лежит в документе
    If DN = 0 And d.Revisions.Count > 0 Then
        For Each rv In d.Range(RgFrom, RgTo).Revisions
            If rv.Type = 2 Then
                For i = a To b - 1
                    If Len(PT(i)) > 0 And rv.Range.Start <= PS(i) And rv.Range.End >= PS(i) + Len(PT(i)) Then LX(i) = True
                Next
            End If
        Next
    End If
End Sub

' Заголовка нет: берём последнюю длинную череду нумерованных строк с годами издания
Private Function FindByShape(ByVal d As Document) As Boolean
    Dim i As Long, from As Long, last As Long, hits As Long, gap As Long, seen As Long, a As Long, b As Long
    Dim n As Long, at As Long, tok As String, body As Long, ok As Boolean, p As Paragraph, t As String
    For i = 1 To NM + 1
        ok = False
        If i > NM Then t = "." Else t = PT(i)
        If Not IsBlank(t) Then
            If i <= NM And Len(t) < 900 Then
                If LeadNumber(t, seen, n, at, tok, body) Then
                    ok = LooksLikeSource(Mid$(t, body))
                    If ok Then seen = n
                ElseIf LooksLikeSource(t) Then
                    ok = d.Range(PS(i), PS(i)).ListFormat.ListType <> 0
                End If
            End If
            If ok Then
                If from = 0 Then from = i: hits = 0
                hits = hits + 1: last = i: gap = 0
            ElseIf from > 0 Then
                gap = gap + 1
                If gap > 2 Or i > NM Then
                    If hits >= 8 Then a = from: b = last + 1
                    from = 0: seen = 0: gap = 0
                End If
            End If
        End If
    Next
    If a = 0 Then Exit Function
    i = a - 1
    For Each p In d.Range(PS(a), PS(b - 1) + 1).Paragraphs
        i = i + 1
        If i >= b Then Exit For
        LL(i) = p.Range.ListFormat.ListType <> 0
        If LL(i) Then LS(i) = p.Range.ListFormat.ListString
    Next
    SetRegion d, 0, a, b
    FindByShape = True
End Function

Private Function LastNumber(ByVal s As String) As Long
    Dim q As Long, p As Long
    For q = Len(s) To 1 Step -1
        If IsDig(Ch(s, q)) Then Exit For
    Next
    If q = 0 Then Exit Function
    p = q
    Do While IsDig(Ch(s, p - 1))
        p = p - 1
    Loop
    If q - p < 5 Then LastNumber = CLng(Mid$(s, p, q - p + 1))
End Function

' Строку, где лежит вычеркнутый текст, не убираем: решение о нём ещё не принято
Private Sub AddEmpty(ByVal i As Long)
    Dim j As Long, z As Long
    If i < NP Then z = PS(i + 1) Else z = PS(i) + 1
    For j = 1 To DN
        If DS(j) >= PS(i) And DS(j) < z Then Exit Sub
    Next
    NEm = NEm + 1
    Em(NEm) = i
End Sub

Public Sub ReadEntries(ByVal d As Document)
    Dim i As Long, last As Long, n As Long, at As Long, tok As String, body As Long, lead As Boolean
    Dim autos As Long, manuals As Long, seenEmpty As Long, struck As Long, e As TEntry, clean As TEntry, restarts As Boolean, num As Long
    NE = 0: NEm = 0
    ReDim En(1 To RgB - RgA + 1): ReDim Em(1 To RgB - RgA + 1)
    For i = RgA To RgB - 1
        If Not LX(i) Then
            If LastNumber(LS(i)) > 0 Then
                If Not IsBlank(PT(i)) Then autos = autos + 1
            ElseIf LeadNumber(PT(i), last, n, at, tok, body) Then
                manuals = manuals + 1: last = n
            End If
        End If
    Next
    Mode = "none"
    If manuals > 0 Then Mode = "manual"
    If autos > 0 And autos >= manuals Then Mode = "auto"
    last = 0
    For i = RgA To RgB - 1
        e = clean
        e.P = i
        If LX(i) Then
            If LL(i) Then struck = struck + 1
        ElseIf Mode = "auto" Then
            num = LastNumber(LS(i))
            If num > 0 Then
                If IsBlank(PT(i)) Then
                    AddEmpty i
                    seenEmpty = seenEmpty + 1
                Else
                    e.Printed = num
                    e.Target = num - seenEmpty - struck
                    e.Text = TrimAll(PT(i))
                    NE = NE + 1: En(NE) = e
                End If
            End If
        Else
            lead = False
            If Mode = "manual" Then lead = LeadNumber(PT(i), last, n, at, tok, body)
            If lead Then
                last = n
                If IsBlank(Mid$(PT(i), body)) Then
                    AddEmpty i
                Else
                    e.Printed = n: e.At = at: e.Tok = tok
                    e.Text = TrimAll(Mid$(PT(i), body))
                    NE = NE + 1: En(NE) = e
                End If
            ElseIf LooksLikeSource(PT(i)) Then
                e.Text = TrimAll(PT(i))
                NE = NE + 1: En(NE) = e
            End If
        End If
    Next
    If Mode = "auto" Then
        For i = 2 To NE
            If En(i).Target <= En(i - 1).Target Then restarts = True
        Next
    End If
    If Mode <> "auto" Or restarts Then
        For i = 1 To NE
            En(i).Target = i
        Next
    End If
    If St(1).FN + St(2).FN + St(3).FN > 0 And NE > 0 Then ReadMarks d
End Sub

' Закладки источников: на них ведут живые ссылки
Private Sub ReadMarks(ByVal d As Document)
    Dim b As Bookmark, was As Boolean, i As Long, a As Long, z As Long, m As Long, s As Long
    was = d.Bookmarks.ShowHidden
    d.Bookmarks.ShowHidden = True
    For Each b In d.Range(RgFrom, RgTo).Bookmarks
        s = b.Start
        a = 1: z = NE + 1
        Do While a < z
            m = (a + z) \ 2
            If PS(En(m).P) <= s Then a = m + 1 Else z = m
        Loop
        i = a - 1
        If InStruck(s, b.End) Then i = 0
        If i > 0 Then
            If PS(En(i).P + 1) > s Or En(i).P = NM Then
                If En(i).Marks = "" Then En(i).Marks = "|"
                En(i).Marks = En(i).Marks & b.Name & "|"
            End If
        End If
    Next
    d.Bookmarks.ShowHidden = was
End Sub

' ---------- Ссылки в тексте ----------

Public Sub ReadCites()
    Dim i As Long, top As Long
    NC = 0
    ReDim Ci(1 To 600)
    top = NE
    For i = 1 To NE
        If En(i).Printed > top Then top = En(i).Printed
    Next
    For i = 1 To NP
        If i > NM Or i < RgA Or i >= RgB Then
            If InStr(PT(i), "[") > 0 Then ScanPara PT(i), i, PK(i), top
        End If
    Next
    For i = 1 To NC
        If St(Ci(i).Story).FN > 0 Then AttachFields Ci(i)
    Next
End Sub

Public Sub ScanPara(ByRef t As String, ByVal i As Long, ByVal k As Long, ByVal top As Long)
    Dim a As Long, b As Long, x As Long, raw As String, G As TGroup, L() As Long, n As Long, j As Long, ok As Boolean
    a = InStr(t, "[")
    Do While a > 0
        b = InStr(a + 1, t, "]")
        If b = 0 Then Exit Do
        x = InStr(a + 1, t, "[")
        If x > 0 And x < b Then
            a = x
        Else
            If b - a > 1 And b - a < 302 Then
                raw = Mid$(t, a, b - a + 1)
                If ParseGroup(raw, G) Then
                    n = NumbersOf(G, L)
                    ok = True
                    For j = 1 To n
                        If L(j) >= 1000 And L(j) > top Then ok = False
                    Next
                    If ok Then
                        NC = NC + 1
                        If NC > UBound(Ci) Then ReDim Preserve Ci(1 To NC * 2)
                        With Ci(NC)
                            .P = i: .Story = k: .At = a: .Raw = raw: .G = G
                            .Live = False: .Broken = False: .Code = ""
                            For j = 1 To G.N
                                If G.It(j).A = BAD Or G.It(j).B = BAD Then .Broken = True
                            Next
                            .Doubt = LooksLikeInterval(Left$(t, a - 1), raw, G)
                            x = a - 24: If x < 1 Then x = 1
                            .Ctx = Right$(Norm(Mid$(t, x, a - x)), 14)
                        End With
                    End If
                End If
            End If
            a = InStr(b + 1, t, "[")
        End If
    Loop
End Sub

Private Sub AttachFields(ByRef c As TCite)
    Dim i As Long, at As Long, f As Long
    at = c.At + 1
    For i = 1 To c.G.N
        at = at + Len(c.G.It(i).Sep) + Len(c.G.It(i).Pre)
        f = FieldAt(c.Story, DocPos(c.Story, PS(c.P), at))
        If f > 0 Then c.G.It(i).MA = St(c.Story).FMark(f): c.Live = True: If c.Code = "" Then c.Code = St(c.Story).FCode(f)
        at = at + Len(c.G.It(i).SA)
        If c.G.It(i).B <> NONE Then
            at = at + Len(c.G.It(i).Dash)
            f = FieldAt(c.Story, DocPos(c.Story, PS(c.P), at))
            If f > 0 Then c.G.It(i).MB = St(c.Story).FMark(f): c.Live = True
            at = at + Len(c.G.It(i).SB)
        End If
        at = at + Len(c.G.It(i).Tail)
    Next
    If c.Live Then c.Doubt = False
End Sub

' ---------- Правка ----------

Public Function Spot(ByVal d As Document, ByVal k As Long, ByVal a As Long, ByVal b As Long) As Range
    If k = 1 Then
        Set Spot = d.Range(a, b)
    Else
        Set Spot = d.StoryRanges(k).Duplicate
        Spot.SetRange a, b
    End If
End Function

' Вносит правки с конца документа к началу. Возвращает, сколько мест не удалось исправить
Public Function ApplyEdits(ByVal d As Document) As Long
    Dim ix() As Long, i As Long, j As Long, x As Long, track As Boolean, failed As Long
    Dim q() As Long, w() As String, nq As Long
    ReDim ix(1 To NEd): ReDim q(1 To NEd): ReDim w(1 To NEd)
    For i = 1 To NEd
        With Ed(i)
            .Pos = DocPos(.Story, PS(.P), .At)
            If .Old = "" Then .PosEnd = .Pos Else .PosEnd = DocPos(.Story, PS(.P), .At + Len(.Old) - 1) + 1
        End With
        x = i: j = i - 1
        Do While j > 0
            If Ed(ix(j)).Story < Ed(x).Story Then Exit Do
            If Ed(ix(j)).Story = Ed(x).Story And Ed(ix(j)).Pos <= Ed(x).Pos Then Exit Do
            ix(j + 1) = ix(j): j = j - 1
        Loop
        ix(j + 1) = x
    Next
    ' каким абзац должен стать
    For i = NEd To 1 Step -1
        With Ed(ix(i))
            x = 0
            If nq > 0 Then x = q(nq)
            If x <> .P Then nq = nq + 1: q(nq) = .P: w(nq) = PT(.P)
            w(nq) = Left$(w(nq), .At - 1) & .Want & Mid$(w(nq), .At + Len(.Old))
        End With
    Next
    track = d.TrackRevisions
    If track Then d.TrackRevisions = False
    On Error Resume Next
    For i = NEd To 1 Step -1
        Err.Clear
        ApplyOne d, Ed(ix(i))
    Next
    On Error GoTo 0
    If track Then d.TrackRevisions = True
    ReadDoc d
    For i = 1 To nq
        If q(i) > NP Then
            failed = failed + 1
        ElseIf PT(q(i)) <> w(i) Then
            failed = failed + 1
        End If
    Next
    ' пустые строки, которые остались от удалённых источников
    If failed = 0 Then
        For i = NEm To 1 Step -1
            If IsBlank(PT(Em(i))) Or Mode = "manual" Then
                d.Range(PS(Em(i)), PS(Em(i))).Paragraphs(1).Range.Delete
            End If
        Next
    End If
    ApplyEdits = failed
End Function

Private Sub ApplyOne(ByVal d As Document, ByRef e As TEdit)
    Dim r As Range, f As Field
    Set r = Spot(d, e.Story, e.Pos, e.PosEnd)
    If e.Old = "" Then r.InsertBefore e.Want: Exit Sub
    If r.Text <> e.Old Then
        Set r = Seek2(d, e)
        If r Is Nothing Then Exit Sub
        e.Pos = r.Start: e.PosEnd = r.End
    End If
    If e.Live And e.Same Then
        For Each f In r.Fields
            If RefMark(f.Code.Text) <> "" Then f.Update
        Next
    ElseIf e.Live And e.Want <> "" Then
        Rebuild d, r, e
    ElseIf r.End - r.Start <> Len(e.Old) Then
        r.Text = e.Want
    Else
        ReplaceMin d, e
    End If
End Sub

' Рядом формула или другой объект, и счёт знаков сбился: ищем ту же запись внутри абзаца
Private Function Seek2(ByVal d As Document, ByRef e As TEdit) As Range
    Dim r As Range, stopAt As Long, n As Long, i As Long, p As Long
    p = InStr(PT(e.P), e.Old)
    Do While p > 0 And p < e.At
        n = n + 1
        p = InStr(p + Len(e.Old), PT(e.P), e.Old)
    Loop
    Set r = Spot(d, e.Story, PS(e.P), PS(e.P)).Paragraphs(1).Range
    stopAt = r.End
    For i = 0 To n
        With r.Find
            .ClearFormatting
            .MatchWildcards = False
            .Forward = True
            .Wrap = 0
            .Text = e.Old
            If Not .Execute Then Exit Function
        End With
        If r.End > stopAt Or r.Text <> e.Old Then Exit Function
        If i < n Then r.Collapse 0
    Next
    Set Seek2 = r
End Function

' Меняет только сами цифры: оформление соседних знаков остаётся как было
Private Sub ReplaceMin(ByVal d As Document, ByRef e As TEdit)
    Dim a() As Long, b() As Long, x() As String, y() As String, n As Long, i As Long, p As Long, z As Long, o As String, w As String
    If Shape(e.Old) = Shape(e.Want) Then
        n = Numbers(e.Old, a, x)
        Numbers e.Want, b, y
        For i = n To 1 Step -1
            If x(i) <> y(i) Then Spot(d, e.Story, e.Pos + a(i) - 1, e.Pos + a(i) - 1 + Len(x(i))).Text = y(i)
        Next
        Exit Sub
    End If
    o = e.Old: w = e.Want
    Do While p < Len(o) And p < Len(w)
        If Mid$(o, p + 1, 1) <> Mid$(w, p + 1, 1) Then Exit Do
        p = p + 1
    Loop
    Do While z < Len(o) - p And z < Len(w) - p
        If Mid$(o, Len(o) - z, 1) <> Mid$(w, Len(w) - z, 1) Then Exit Do
        z = z + 1
    Loop
    Spot(d, e.Story, e.Pos + p, e.PosEnd - z).Text = Mid$(w, p + 1, Len(w) - p - z)
End Sub

Private Function Numbers(ByRef s As String, ByRef at() As Long, ByRef v() As String) As Long
    Dim p As Long, q As Long, n As Long
    ReDim at(1 To Len(s) + 1): ReDim v(1 To Len(s) + 1)
    p = 1
    Do While p <= Len(s)
        If IsDig(Ch(s, p)) Then
            q = EatDigits(s, p)
            n = n + 1: at(n) = p: v(n) = Mid$(s, p, q - p)
            p = q
        Else
            p = p + 1
        End If
    Loop
    Numbers = n
End Function

' Состав скобок изменился: набираем запись заново, каждый номер снова живая ссылка
Public Sub Rebuild(ByVal d As Document, ByVal r As Range, ByRef e As TEdit)
    Dim G As TGroup, m() As String, off() As Long, ln() As Long, n As Long, i As Long, at As Long, base As Long, rest As String, f As Field, look As Font
    If Not ParseGroup(e.Want, G) Then Exit Sub
    m = Split(e.Marks, "|")
    ReDim off(1 To G.N * 2): ReDim ln(1 To G.N * 2)
    at = 1
    For i = 1 To G.N
        at = at + Len(G.It(i).Sep) + Len(G.It(i).Pre)
        n = n + 1: off(n) = at: ln(n) = Len(G.It(i).SA)
        at = at + ln(n)
        If G.It(i).B <> NONE Then
            at = at + Len(G.It(i).Dash)
            n = n + 1: off(n) = at: ln(n) = Len(G.It(i).SB)
            at = at + ln(n)
        End If
        at = at + Len(G.It(i).Tail)
    Next
    i = InStr(e.Code, RefMark(e.Code))
    rest = Trim$(Mid$(e.Code, i + Len(RefMark(e.Code))))
    If Left$(rest, 1) = """" Then rest = Trim$(Mid$(rest, 2))
    If r.Fields.Count > 0 Then Set look = r.Fields(1).Result.Characters(1).Font.Duplicate
    base = r.Start
    r.Text = e.Want
    For i = n To 1 Step -1
        If Not look Is Nothing Then Spot(d, e.Story, base + off(i), base + off(i) + ln(i)).Font = look
        If m(i - 1) <> "" Then
            Set f = d.Fields.Add(Spot(d, e.Story, base + off(i), base + off(i) + ln(i)), -1, "REF " & m(i - 1) & " " & rest, False)
        End If
    Next
End Sub

Public Sub PushEdit(ByRef e As TEdit)
    NEd = NEd + 1
    If NEd > UBound(Ed) Then ReDim Preserve Ed(1 To NEd * 2)
    Ed(NEd) = e
End Sub
