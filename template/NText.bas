Option Explicit
' Разбор текста: ссылки в скобках, строки списка литературы. О Word ничего не знает.

Public Const NONE As Long = -2       ' второго числа нет: это не диапазон
Public Const BAD As Long = -1        ' номера не видно, вместо него «Ошибка!»
Public Const NOWP As Long = 100000   ' NOWP + n: номер по нынешнему списку
Public Const DEAD As Long = 200000   ' источника нет ни в прежнем, ни в нынешнем списке

Public Type TItem
    Sep As String
    Pre As String
    A As Long
    B As Long
    Dash As String
    Tail As String
    SA As String
    SB As String
    MA As String
    MB As String
    DA As Long
    DB As Long
End Type

Public Type TGroup
    N As Long
    It() As TItem
    Rest As String
End Type

Private LocWords() As String
Private Prefixes As String
Private Ready As Boolean

Private Sub Init()
    If Ready Then Exit Sub
    LocWords = Split("табл разд прил стр рис vol fig гл пп pp ch ст с c п p т t ч л № §", " ")
    Prefixes = " см ср напр например цит по также подробнее подробно see also e.g cf "
    Ready = True
End Sub

' Русские строки сборка записывает кодами букв
Public Function U(ByVal h As String) As String
    Dim i As Long, r As String
    r = Space$(Len(h) \ 4)
    For i = 1 To Len(h) \ 4
        Mid$(r, i, 1) = ChrW(CLng("&H" & Mid$(h, i * 4 - 3, 4)))
    Next
    U = r
End Function

Public Function Ch(ByRef s As String, ByVal i As Long) As Long
    If i < 1 Or i > Len(s) Then Exit Function
    Ch = AscW(Mid$(s, i, 1)) And &HFFFF&
End Function

Public Function IsSp(ByVal c As Long) As Boolean
    IsSp = c = 32 Or c = 160 Or (c >= 9 And c <= 13) Or c = &H2009& Or c = &H202F& Or c = &H2007&
End Function

Public Function IsDig(ByVal c As Long) As Boolean
    IsDig = c >= 48 And c <= 57
End Function

Public Function IsDash(ByVal c As Long) As Boolean
    IsDash = c = 45 Or c = 30 Or (c >= &H2010& And c <= &H2014&) Or c = &H2212&
End Function

Public Function Fold(ByVal c As Long) As Long
    Fold = c
    If c >= 65 And c <= 90 Then
        Fold = c + 32
    ElseIf c >= &HC0& And c <= &HDE& And c <> &HD7& Then
        Fold = c + 32
    ElseIf c >= &H410& And c <= &H42F& Then
        Fold = c + 32
    ElseIf c >= &H400& And c <= &H40F& Then
        Fold = c + 80
    End If
End Function

Public Function IsLet(ByVal c As Long) As Boolean
    c = Fold(c)
    IsLet = (c >= 97 And c <= 122) Or (c >= &HDF& And c <= &H24F& And c <> &HF7&) Or (c >= &H370& And c <= &H3FF&) Or (c >= &H430& And c <= &H52F&)
End Function

Public Function IsCap(ByVal c As Long) As Boolean
    IsCap = Fold(c) <> c
End Function

Public Function Low(ByVal s As String) As String
    Dim i As Long, c As Long
    For i = 1 To Len(s)
        c = Ch(s, i)
        If Fold(c) <> c Then Mid$(s, i, 1) = ChrW(Fold(c))
    Next
    Low = s
End Function

' Только буквы и цифры, строчные, через один пробел
Public Function Norm(ByVal s As String) As String
    Dim i As Long, c As Long, n As Long, r As String, gap As Boolean
    r = Space$(Len(s) + 1)
    For i = 1 To Len(s)
        c = Fold(Ch(s, i))
        If c = &H451& Then c = &H435&
        If IsLet(c) Or IsDig(c) Then
            If gap And n > 0 Then n = n + 1
            n = n + 1
            Mid$(r, n, 1) = ChrW(c)
            gap = False
        Else
            gap = True
        End If
    Next
    Norm = Left$(r, n)
End Function

Public Function EatSpaces(ByRef s As String, ByVal p As Long) As Long
    Do While IsSp(Ch(s, p))
        p = p + 1
    Loop
    EatSpaces = p
End Function

Public Function EatDigits(ByRef s As String, ByVal p As Long) As Long
    Do While IsDig(Ch(s, p))
        p = p + 1
    Loop
    EatDigits = p
End Function

Public Function TrimAll(ByVal s As String) As String
    Dim a As Long, b As Long, c As Long
    a = EatSpaces(s, 1)
    b = Len(s)
    Do While b >= a
        c = Ch(s, b)
        If Not (IsSp(c) Or c = 7) Then Exit Do
        b = b - 1
    Loop
    TrimAll = Mid$(s, a, b - a + 1)
End Function

Public Function IsBlank(ByVal s As String) As Boolean
    Dim i As Long, c As Long
    For i = 1 To Len(s)
        c = Ch(s, i)
        If Not (IsSp(c) Or c = 7 Or c = &H200B& Or c = &HFEFF&) Then Exit Function
    Next
    IsBlank = True
End Function

' Номер или «Ошибка! Источник ссылки не найден.» на его месте. 0 – не то и не другое
Private Function EatNum(ByRef s As String, ByVal p As Long, ByRef v As Long) As Long
    Dim q As Long, c As Long
    q = EatDigits(s, p)
    If q > p Then
        If q - p > 4 Or Ch(s, p) = 48 Then Exit Function
        v = CLng(Mid$(s, p, q - p))
        EatNum = q
        Exit Function
    End If
    If Mid$(s, p, 7) = "Ошибка!" Then
        q = p + 7
    ElseIf Mid$(s, p, 6) = "Error!" Then
        q = p + 6
    Else
        Exit Function
    End If
    Do
        c = Ch(s, q)
        If c = 0 Or c = 59 Then Exit Do
        If c = 46 Then q = q + 1: Exit Do
        If q - p > 68 Then Exit Function
        q = q + 1
    Loop
    v = BAD
    EatNum = q
End Function

Private Function EatSep(ByRef s As String, ByVal p As Long) As Long
    Dim q As Long, r As Long, w As String
    q = EatSpaces(s, p)
    If Ch(s, q) = 44 Or Ch(s, q) = 59 Then EatSep = EatSpaces(s, q + 1): Exit Function
    If q = p Then Exit Function
    r = q
    Do While Ch(s, r) <> 0 And Not IsSp(Ch(s, r))
        r = r + 1
    Loop
    w = Low(Mid$(s, q, r - q))
    If (w = "и" Or w = "and" Or w = "&") And IsSp(Ch(s, r)) Then EatSep = EatSpaces(s, r)
End Function

Private Function EatPrefix(ByRef s As String, ByVal p As Long) As Long
    Dim q As Long, r As Long
    q = EatSpaces(s, p)
    Do
        r = q
        Do While IsLet(Ch(s, r)) Or (Ch(s, r) = 46 And r > q And IsLet(Ch(s, r + 1)))
            r = r + 1
        Loop
        If r = q Then Exit Do
        If InStr(Prefixes, " " & Low(Mid$(s, q, r - q)) & " ") = 0 Then Exit Do
        Do While Ch(s, r) = 46 Or Ch(s, r) = 58 Or Ch(s, r) = 44
            r = r + 1
        Loop
        If Not IsSp(Ch(s, r)) Then Exit Do
        q = EatSpaces(s, r)
    Loop
    EatPrefix = q
End Function

Private Function EatValue(ByRef s As String, ByVal p As Long) As Long
    Dim q As Long
    q = EatDigits(s, p)
    If q = p Then
        Do While Ch(s, q) <> 0 And InStr("IVXLCivxlc", Mid$(s, q, 1)) > 0
            q = q + 1
        Loop
        If IsLet(Ch(s, q)) Then Exit Function
    End If
    If q > p Then EatValue = q
End Function

' «, с. 45–47», «т. 2»: место внутри источника
Private Function EatPlace(ByRef s As String, ByVal p As Long) As Long
    Dim q As Long, r As Long, x As Long, y As Long, i As Long, ok As Boolean, w As String
    q = EatSpaces(s, p)
    If Ch(s, q) = 44 Then q = EatSpaces(s, q + 1)
    For i = 0 To UBound(LocWords)
        w = LocWords(i)
        If Low(Mid$(s, q, Len(w))) = w Then
            r = q + Len(w)
            ok = True
            If Ch(s, r) = 46 Then
                r = EatSpaces(s, r + 1)
            ElseIf IsSp(Ch(s, r)) Then
                r = EatSpaces(s, r)
            ElseIf Not IsDig(Ch(s, r)) Then
                ok = False
            End If
            If ok Then
                x = EatValue(s, r)
                If x > 0 Then
                    y = EatSpaces(s, x)
                    If IsDash(Ch(s, y)) Then
                        y = EatValue(s, EatSpaces(s, y + 1))
                        If y > 0 Then x = y
                    End If
                    EatPlace = x
                    Exit Function
                End If
            End If
        End If
    Next
End Function

' «с. 45, 47»: ещё одна страница
Private Function EatMore(ByRef s As String, ByVal p As Long) As Long
    Dim q As Long, x As Long, y As Long, z As Long
    q = EatSpaces(s, p)
    If Ch(s, q) <> 44 Then Exit Function
    q = EatSpaces(s, q + 1)
    x = EatDigits(s, q)
    If x = q Then Exit Function
    y = EatSpaces(s, x)
    If IsDash(Ch(s, y)) Then
        y = EatSpaces(s, y + 1)
        z = EatDigits(s, y)
        If z > y Then x = z
    End If
    EatMore = x
End Function

' «[см. 4, с. 5; 7–9]» → части. False: это не ссылка
Public Function ParseGroup(ByVal raw As String, ByRef G As TGroup) As Boolean
    Dim s As String, p As Long, q As Long, r As Long, x As Long, v As Long
    Dim e As TItem, clean As TItem
    Init
    s = Mid$(raw, 2, Len(raw) - 2)
    G.N = 0
    G.Rest = ""
    ReDim G.It(1 To 8)
    p = 1
    Do
        e = clean
        If G.N > 0 Then
            q = EatSep(s, p)
            If q = 0 Then Exit Function
            e.Sep = Mid$(s, p, q - p)
            p = q
        End If
        q = EatPrefix(s, p)
        e.Pre = Mid$(s, p, q - p)
        p = q
        q = EatNum(s, p, v)
        If q = 0 Then Exit Function
        e.A = v
        e.SA = Mid$(s, p, q - p)
        e.B = NONE
        p = q
        q = EatSpaces(s, p)
        If IsDash(Ch(s, q)) Then
            r = EatSpaces(s, q + 1)
            x = EatNum(s, r, v)
            If x > 0 Then
                e.Dash = Mid$(s, p, r - p)
                e.B = v
                e.SB = Mid$(s, r, x - r)
                p = x
                If e.A <> BAD And e.B <> BAD And e.B <= e.A Then Exit Function
            End If
        End If
        e.DA = e.A
        e.DB = e.B
        q = EatPlace(s, p)
        Do While q > 0
            e.Tail = e.Tail & Mid$(s, p, q - p)
            p = q
            Do
                q = EatMore(s, p)
                If q = 0 Then Exit Do
                If EatPlace(s, q) > 0 Then Exit Do
                e.Tail = e.Tail & Mid$(s, p, q - p)
                p = q
            Loop
            q = EatPlace(s, p)
        Loop
        PushItem G, e
        If EatSpaces(s, p) > Len(s) Then
            G.Rest = Mid$(s, p)
            ParseGroup = True
            Exit Function
        End If
    Loop
End Function

Public Sub PushItem(ByRef G As TGroup, ByRef e As TItem)
    G.N = G.N + 1
    If G.N > UBound(G.It) Then ReDim Preserve G.It(1 To G.N * 2)
    G.It(G.N) = e
End Sub

' Номера источников из ссылки, диапазоны раскрыты. Возвращает их количество
Public Function NumbersOf(ByRef G As TGroup, ByRef L() As Long) As Long
    Dim i As Long, k As Long, n As Long
    ReDim L(1 To 16)
    For i = 1 To G.N
        If G.It(i).A <> BAD Then PushLong L, n, G.It(i).A
        If G.It(i).B <> NONE And G.It(i).B <> BAD Then
            If G.It(i).A <> BAD Then
                For k = G.It(i).A + 1 To G.It(i).B - 1
                    PushLong L, n, k
                Next
            End If
            PushLong L, n, G.It(i).B
        End If
    Next
    NumbersOf = n
End Function

Public Sub PushLong(ByRef L() As Long, ByRef n As Long, ByVal v As Long)
    n = n + 1
    If n > UBound(L) Then ReDim Preserve L(1 To n * 2)
    L(n) = v
End Sub

' «45 [38; 52]» в медицинском тексте – почти всегда медиана с квартилями
Public Function LooksLikeInterval(ByVal before As String, ByVal raw As String, ByRef G As TGroup) As Boolean
    Dim i As Long, body As String, pair As Boolean, dec As Long, t As String, c As Long
    For i = 1 To G.N
        If G.It(i).Tail <> "" Or G.It(i).Pre <> "" Then Exit Function
    Next
    body = Mid$(raw, 2, Len(raw) - 2)
    dec = Decimals(body)
    If G.N = 2 Then pair = InStr(G.It(2).Sep, ";") > 0
    If G.N = 1 Then pair = G.It(1).B <> NONE
    If Not pair And dec = 0 Then Exit Function
    If dec = 59 Then LooksLikeInterval = True: Exit Function
    If StatWord(Right$(before, 44)) Then LooksLikeInterval = True: Exit Function
    t = TrimAll(before)
    c = Ch(t, Len(t))
    If c = 37 Then LooksLikeInterval = True: Exit Function
    If Not IsDig(c) Then Exit Function
    If IsYear(Right$(t, 4)) And Not IsDig(Ch(t, Len(t) - 4)) Then Exit Function
    LooksLikeInterval = True
End Function

Private Function IsYear(ByVal s As String) As Boolean
    IsYear = Len(s) = 4 And (Left$(s, 2) = "19" Or Left$(s, 2) = "20") And EatDigits(s, 1) = 5
End Function

' «3,5; 4,7» → знак между числами, иначе 0
Private Function Decimals(ByVal s As String) As Long
    Dim p As Long, c As Long
    p = OneDecimal(s, EatSpaces(s, 1))
    If p = 0 Then Exit Function
    p = EatSpaces(s, p)
    c = Ch(s, p)
    If c <> 59 And Not IsDash(c) Then Exit Function
    p = OneDecimal(s, EatSpaces(s, p + 1))
    If p = 0 Then Exit Function
    If EatSpaces(s, p) > Len(s) Then Decimals = c
End Function

Private Function OneDecimal(ByRef s As String, ByVal p As Long) As Long
    Dim q As Long, r As Long
    q = EatDigits(s, p)
    If q = p Or Ch(s, q) <> 44 Then Exit Function
    r = EatDigits(s, q + 1)
    If r > q + 1 Then OneDecimal = r
End Function

Private Function StatWord(ByVal s As String) As Boolean
    Dim w() As String, i As Long, p As Long, q As Long, stem As Boolean
    s = Low(s)
    For i = Len(s) To 1 Step -1
        If InStr(".[]", Mid$(s, i, 1)) > 0 Then s = Mid$(s, i + 1): Exit For
    Next
    w = Split("ди ci iqr me ме q1 медиан интервал размах квартил", " ")
    For i = 0 To UBound(w)
        stem = Len(w(i)) > 3
        p = InStr(s, w(i))
        Do While p > 0
            q = p + Len(w(i))
            If Not IsLet(Ch(s, p - 1)) Then
                If stem Then
                    Do While IsLet(Ch(s, q))
                        q = q + 1
                    Loop
                End If
                If Not IsLet(Ch(s, q)) And Len(s) - q < 24 Then StatWord = True: Exit Function
            End If
            p = InStr(p + 1, s, w(i))
        Loop
    Next
End Function

' ---------- Список литературы ----------

Public Function IsBibHead(ByVal t As String) As Boolean
    Dim w() As String, n As Long, s As String, p As Long
    If Len(t) = 0 Or Len(t) > 120 Then Exit Function
    s = TrimAll(t)
    If s = "" Then Exit Function
    p = Ch(s, Len(s))
    If IsDig(p) Then Exit Function
    s = Norm(s)
    If Left$(s, 6) = "глава " Then s = Mid$(s, 7)
    If Left$(s, 7) = "раздел " Then s = Mid$(s, 8)
    ' номер раздела: «5», «5 1», «iv»
    Do
        p = 1
        Do While IsDig(Ch(s, p)) Or (Ch(s, p) <> 0 And InStr("ivx", Mid$(s, p, 1)) > 0)
            p = p + 1
        Loop
        If p = 1 Or Ch(s, p) <> 32 Then Exit Do
        s = Mid$(s, p + 1)
    Loop
    If InStr("|библиографический список|библиография|литература|использованная литература|цитируемая литература|цитированная литература|", "|" & s & "|") > 0 Then IsBibHead = True: Exit Function
    If InStr("|использованные источники|литературные источники|источники и литература|references|bibliography|literature|literature cited|works cited|", "|" & s & "|") > 0 Then IsBibHead = True: Exit Function
    If Left$(s, 19) = "библиографический с" Then s = Mid$(s, 19)
    If Left$(s, 7) <> "список " Then Exit Function
    w = Split(s, " ")
    n = UBound(w)
    If n > 2 Then If (w(n) = "литературы" Or w(n) = "источников") And w(n - 1) = "и" Then n = n - 2
    If n < 1 Or n > 4 Then Exit Function
    IsBibHead = w(n) = "литературы" Or w(n) = "источников"
End Function

Private Function Starts(ByRef s As String, ByVal list As String) As Boolean
    Dim w() As String, i As Long
    w = Split(list, "|")
    For i = 0 To UBound(w)
        If Left$(s, Len(w(i))) = w(i) Then Starts = True: Exit Function
    Next
End Function

Public Function IsAfterBib(ByVal t As String) As Boolean
    Dim s As String
    If Len(t) >= 200 Then Exit Function
    s = Norm(t)
    If Not Starts(s, "приложени|список сокращений|список иллюстра|список рисунков|список таблиц|список опубликованных|список публикаций|список условных|перечень |благодарност|словарь|глоссарий|указатель|append|acknowledg") Then Exit Function
    IsAfterBib = Not HasYear(t)
End Function

Public Function IsSubHead(ByVal t As String) As Boolean
    Dim w() As String, i As Long
    t = Norm(t)
    w = Split("отечествен зарубежн иностранн русск английск литератур источник норматив электронн интернет диссертац книг стать периодич архив", " ")
    For i = 0 To UBound(w)
        If InStr(t, w(i)) > 0 Then IsSubHead = True: Exit Function
    Next
End Function

Public Function HasYear(ByRef t As String) As Boolean
    Dim p As Long, q As Long, c As String
    p = 1
    Do While p <= Len(t)
        If IsDig(Ch(t, p)) Then
            q = EatDigits(t, p)
            If q - p = 4 Then
                c = Mid$(t, p, 2)
                If c = "18" Or c = "19" Or c = "20" Then HasYear = True: Exit Function
            End If
            p = q
        Else
            p = p + 1
        End If
    Loop
End Function

Public Function LooksLikeSource(ByVal t As String) As Boolean
    Dim c As Long, s As String
    t = TrimAll(t)
    If Len(t) <= 30 Then Exit Function
    c = Ch(t, 1)
    If Not (IsCap(c) Or c = 34 Or c = 171 Or c = &H201C& Or c = 91) Then Exit Function
    s = Low(t)
    If Starts(s, "url|doi|режим доступа|issn|isbn") Then Exit Function
    LooksLikeSource = HasYear(t) Or InStr(s, "doi") > 0 Or InStr(s, "http") > 0 Or InStr(s, "www.") > 0 Or InStr(s, "//") > 0
End Function

' Номер, набранный руками в начале строки: «5. », «[5] », «5) », «5 Иванов».
' at и tok – где он стоит, body – с какого знака начинается сам источник
Public Function LeadNumber(ByRef t As String, ByVal last As Long, ByRef n As Long, ByRef at As Long, ByRef tok As String, ByRef body As Long) As Boolean
    Dim p As Long, q As Long, c As Long, x As Long
    p = EatSpaces(t, 1)
    at = p
    If Ch(t, p) = 91 Then
        q = EatDigits(t, p + 1)
        If q = p + 1 Or q > p + 5 Or Ch(t, q) <> 93 Then Exit Function
        n = CLng(Mid$(t, p + 1, q - p - 1))
        q = q + 1
        If Ch(t, q) = 46 Then q = q + 1
    Else
        q = EatDigits(t, p)
        If q = p Or q > p + 4 Then Exit Function
        n = CLng(Mid$(t, p, q - p))
        c = Ch(t, q)
        If c = 46 Or c = 41 Then
            If IsDig(Ch(t, q + 1)) Then Exit Function
            q = q + 1
        ElseIf c <> 9 Then
            x = EatSpaces(t, q)
            c = Ch(t, x)
            If x = q Or Not (IsCap(c) Or c = 171 Or c = 34 Or c = &H201C&) Then Exit Function
            If Not (n > last And n <= last + 60) Then Exit Function
        End If
    End If
    tok = Mid$(t, p, q - p)
    body = EatSpaces(t, q)
    LeadNumber = True
End Function

' Доля общих слов, от 0 до 1
Public Function Similar(ByVal a As String, ByVal b As String) As Double
    Dim x() As String, y() As String, used() As Boolean, i As Long, j As Long, hit As Long
    If a = "" Or b = "" Then Exit Function
    x = Split(Norm(a), " ")
    y = Split(Norm(b), " ")
    If UBound(x) < 0 Or UBound(y) < 0 Then Exit Function
    ReDim used(UBound(y))
    For i = 0 To UBound(x)
        For j = 0 To UBound(y)
            If Not used(j) Then
                If x(i) = y(j) Then used(j) = True: hit = hit + 1: Exit For
            End If
        Next
    Next
    Similar = 2 * hit / (UBound(x) + UBound(y) + 2)
End Function

' «#» на месте каждого числа: видно, изменился ли состав скобок
Public Function Shape(ByVal s As String) As String
    Dim p As Long, q As Long
    p = 1
    Do While p <= Len(s)
        If IsDig(Ch(s, p)) Then
            q = EatDigits(s, p)
            Shape = Shape & "#"
            p = q
        Else
            Shape = Shape & Mid$(s, p, 1)
            p = p + 1
        End If
    Loop
End Function
