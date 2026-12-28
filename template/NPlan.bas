Option Explicit
' Сравнение прежнего списка с нынешним и расчёт правок.

' Память о списке: номер, начало текста, закладки; записи ссылок и слова перед ними
Public NB As Long, BN() As Long, BT() As String, BM() As String
Public BCN As Long, BC() As String, BX() As String
Public NG As Long, GN() As Long             ' номера, удалённые раньше

Public NRem As Long, RemN() As Long, RemT() As String
Public NMerged As Long, MerN() As Long, MerT() As String
Public NRep As Long, RepB() As Long, RepC() As Long
Public NAdd As Long, NLost As Long, NDoubt As Long, Checks As String
Public NCiteEd As Long, NListEd As Long

Private ToCur() As Long, ToBase() As Long, KB() As String, KC() As String
Private MapTop As Long, MapHas() As Boolean, MapTo() As Long, Ambig() As Boolean
Private ShTop As Long, Sh() As Long
Private OldMark As Collection, NowMark As Collection

Private Const R0 As Long = &HE000&
Private Const R1 As Long = &HE001&
Private Const R2 As Long = &HE002&
Private Const WHOLE As Long = 1500    ' сколько знаков источника храним для истории

' ---------- Память ----------

' printed – первый взгляд на документ: верим номерам, набранным в списке руками
Public Sub TakeBase(ByVal printed As Boolean)
    Dim i As Long, n As Long
    NB = 0
    NG = 0
    ReDim BN(1 To NE + 1): ReDim BT(1 To NE + 1): ReDim BM(1 To NE + 1): ReDim GN(1 To 1)
    For i = 1 To NE
        n = En(i).Target
        If printed And Mode = "manual" Then n = En(i).Printed
        If n > 0 Then
            NB = NB + 1
            BN(NB) = n
            BT(NB) = Left$(En(i).Text, WHOLE)
            BM(NB) = En(i).Marks
        End If
    Next
    TakeCites
End Sub

Public Sub TakeCites()
    Dim i As Long
    BCN = 0
    ReDim BC(1 To NC + 1): ReDim BX(1 To NC + 1)
    For i = 1 To NC
        If Ci(i).Story = 1 Then BCN = BCN + 1: BC(BCN) = Ci(i).Raw: BX(BCN) = Ci(i).Ctx
    Next
End Sub

Public Function PackBase() As String
    Dim a() As String, i As Long, f As String
    f = ChrW(R1)
    ReDim a(1 To NB + BCN + NG + 1)
    For i = 1 To NB
        a(i) = "e" & f & BN(i) & f & BT(i) & f & BM(i)
    Next
    For i = 1 To BCN
        a(NB + i) = "c" & f & BC(i) & f & BX(i)
    Next
    For i = 1 To NG
        a(NB + BCN + i) = "g" & f & GN(i)
    Next
    PackBase = Join(a, ChrW(R0))
End Function

Public Sub UnpackBase(ByVal s As String)
    Dim a() As String, v() As String, i As Long, n As Long
    a = Split(s, ChrW(R0))
    n = UBound(a) + 2
    NB = 0: BCN = 0: NG = 0
    ReDim BN(1 To n): ReDim BT(1 To n): ReDim BM(1 To n): ReDim BC(1 To n): ReDim BX(1 To n): ReDim GN(1 To n)
    For i = 0 To UBound(a)
        v = Split(a(i), ChrW(R1))
        If UBound(v) > 0 Then
            If v(0) = "e" Then
                NB = NB + 1: BN(NB) = CLng(v(1)): BT(NB) = v(2): BM(NB) = v(3)
            ElseIf v(0) = "c" Then
                BCN = BCN + 1: BC(BCN) = v(1): BX(BCN) = v(2)
            ElseIf v(0) = "g" Then
                NG = NG + 1: GN(NG) = CLng(v(1))
            End If
        End If
    Next
End Sub

' «Источник удалили раньше»: восстанавливаем прежнюю нумерацию
Public Sub ShiftBase(ByRef L() As Long, ByVal n As Long)
    Dim i As Long, k As Long, j As Long, hit As Boolean
    TakeBase False
    ReDim GN(1 To n + 1)
    For i = 1 To NB
        Do
            k = k + 1
            hit = False
            For j = 1 To n
                If L(j) = k Then hit = True
            Next
        Loop While hit
        BN(i) = k
    Next
    NG = n
    For j = 1 To n
        GN(j) = L(j)
    Next
End Sub

' ---------- Поиск по ключу ----------

Private Function Idx(ByVal c As Collection, ByVal key As String) As Long
    On Error Resume Next
    Idx = c("k" & key)
End Function

Private Sub Pin(ByVal c As Collection, ByVal key As String, ByVal v As Long)
    On Error Resume Next
    c.Add v, "k" & key
End Sub

Private Sub PutMarks(ByVal c As Collection, ByVal marks As String, ByVal v As Long)
    Dim a() As String, i As Long
    If marks = "" Then Exit Sub
    a = Split(marks, "|")
    For i = 0 To UBound(a)
        If a(i) <> "" Then Pin c, a(i), v
    Next
End Sub

' ---------- Кто есть кто ----------

Private Sub Tie(ByVal i As Long, ByVal j As Long)
    ToCur(i) = j
    ToBase(j) = i
End Sub

' На месте одного источника теперь другой
Private Sub Swap(ByVal i As Long, ByVal j As Long)
    NRep = NRep + 1
    RepB(NRep) = i
    RepC(NRep) = j
End Sub

Private Sub Uniq(ByRef k() As String, ByVal n As Long, ByRef c As Collection, ByRef cnt() As Long)
    Dim i As Long, j As Long
    Set c = New Collection
    ReDim cnt(1 To n + 1)
    For i = 1 To n
        j = Idx(c, k(i))
        If j = 0 Then Pin c, k(i), i: j = i
        cnt(j) = cnt(j) + 1
    Next
End Sub

Private Function SlotB(ByVal i As Long) As String
    Dim a As Long, b As Long
    a = i - 1
    Do While a > 0
        If ToCur(a) > 0 Then Exit Do
        a = a - 1
    Loop
    b = i + 1
    Do While b <= NB
        If ToCur(b) > 0 Then Exit Do
        b = b + 1
    Loop
    If a > 0 Then SlotB = CStr(ToCur(a))
    SlotB = SlotB & ":"
    If b <= NB Then SlotB = SlotB & ToCur(b)
End Function

Private Function SlotC(ByVal j As Long) As String
    Dim a As Long, b As Long
    a = j - 1
    Do While a > 0
        If ToBase(a) > 0 Then Exit Do
        a = a - 1
    Loop
    b = j + 1
    Do While b <= NE
        If ToBase(b) > 0 Then Exit Do
        b = b + 1
    Loop
    If a > 0 Then SlotC = CStr(a)
    SlotC = SlotC & ":"
    If b <= NE Then SlotC = SlotC & b
End Function

Private Sub MatchUp()
    Dim i As Long, j As Long, k As Long, a() As String, mk As New Collection
    Dim cb As Collection, cc As Collection, nbk() As Long, nck() As Long, x As Long, y As Long
    Dim best As Double, bi As Long, bj As Long, s As Double, far As Long
    Dim fb() As Long, fc() As Long, nfb As Long, nfc As Long, zb() As String, zc() As String, sc() As Double
    ReDim ToCur(1 To NB + 1): ReDim ToBase(1 To NE + 1): ReDim KB(1 To NB + 1): ReDim KC(1 To NE + 1)
    NRep = 0
    ReDim RepB(1 To NB + 1): ReDim RepC(1 To NB + 1)
    For i = 1 To NB
        KB(i) = Norm(Left$(BT(i), KEEP))
    Next
    For j = 1 To NE
        KC(j) = Norm(Left$(En(j).Text, KEEP))
        PutMarks mk, En(j).Marks, j
    Next
    ' 0. По закладке
    For i = 1 To NB
        If BM(i) <> "" Then
            a = Split(BM(i), "|")
            For k = 0 To UBound(a)
                If a(k) <> "" Then
                    j = Idx(mk, a(k))
                    If j > 0 Then
                        If ToBase(j) = 0 Then
                            Tie i, j
                            If KB(i) <> KC(j) Then If Similar(KB(i), KC(j)) < 0.5 Then Swap i, j
                            Exit For
                        End If
                    End If
                End If
            Next
        End If
    Next
    ' 1. По тексту
    Uniq KB, NB, cb, nbk
    Uniq KC, NE, cc, nck
    For i = 1 To NB
        If ToCur(i) = 0 Then
            j = Idx(cc, KB(i))
            If j > 0 Then If nck(j) = 1 And ToBase(j) = 0 And nbk(Idx(cb, KB(i))) = 1 Then Tie i, j
        End If
    Next
    ' повторы: смотрим на соседей
    Do
        best = -1000000#
        For i = 1 To NB
            If ToCur(i) = 0 Then
                If Idx(cc, KB(i)) > 0 Then
                    For j = 1 To NE
                        If ToBase(j) = 0 Then
                            If KB(i) = KC(j) Then
                                s = -Abs(i - j)
                                If i > 1 And j > 1 Then If KB(i - 1) = KC(j - 1) Then s = s + 100000
                                If i < NB And j < NE Then If KB(i + 1) = KC(j + 1) Then s = s + 100000
                                If s > best Then best = s: bi = i: bj = j
                            End If
                        End If
                    Next
                End If
            End If
        Next
        If best < -999999 Then Exit Do
        Tie bi, bj
    Loop
    ' 2. Похожие: источник отредактировали
    ReDim fb(1 To NB + 1): ReDim fc(1 To NE + 1): ReDim zb(1 To NB + 1): ReDim zc(1 To NE + 1)
    For i = 1 To NB
        If ToCur(i) = 0 Then nfb = nfb + 1: fb(nfb) = i: zb(nfb) = SlotB(i)
    Next
    For j = 1 To NE
        If ToBase(j) = 0 Then nfc = nfc + 1: fc(nfc) = j: zc(nfc) = SlotC(j)
    Next
    If nfb = 0 Or nfc = 0 Then Exit Sub
    ReDim sc(1 To nfb, 1 To nfc)
    For x = 1 To nfb
        For y = 1 To nfc
            If zb(x) = zc(y) Then
                s = Similar(KB(fb(x)), KC(fc(y)))
                If s >= 0.5 Then sc(x, y) = s + 0.2
            ElseIf CDbl(nfb) * nfc < 3000 Then
                s = Similar(KB(fb(x)), KC(fc(y)))
                If s >= 0.8 Then sc(x, y) = s
            End If
        Next
    Next
    Do
        best = 0
        For x = 1 To nfb
            For y = 1 To nfc
                If sc(x, y) > best Then If ToCur(fb(x)) = 0 And ToBase(fc(y)) = 0 Then best = sc(x, y): bi = x: bj = y
            Next
        Next
        If best = 0 Then Exit Do
        Tie fb(bi), fc(bj)
    Loop
    ' 3. На том же месте один исчез и один появился: источник заменили
    For x = 1 To nfb
        If ToCur(fb(x)) = 0 Then
            k = 0: far = 0: bj = 0
            For i = 1 To nfb
                If ToCur(fb(i)) = 0 And zb(i) = zb(x) Then k = k + 1
            Next
            For y = 1 To nfc
                If ToBase(fc(y)) = 0 And zc(y) = zb(x) Then far = far + 1: bj = fc(y)
            Next
            If k = 1 And far = 1 Then Tie fb(x), bj: Swap fb(x), bj
        End If
    Next
End Sub

' Чем нынешний список отличается от прежнего, одной строкой
Public Function Sign() As String
    Dim a() As String, j As Long
    ReDim a(0 To NE)
    a(0) = NRem & "/" & NMerged & "/" & NListEd & "/" & NEm
    For j = 1 To NE
        If ToBase(j) > 0 Then a(j) = CStr(BN(ToBase(j)))
    Next
    Sign = Join(a, ",")
End Function

Public Function AddedAt(ByVal p As Long) As Boolean
    Dim j As Long
    For j = 1 To NE
        If En(j).P = p Then AddedAt = ToBase(j) = 0: Exit Function
    Next
End Function

Public Function AddedList(ByRef L() As Long) As Long
    Dim j As Long, n As Long
    ReDim L(1 To 8)
    For j = 1 To NE
        If ToBase(j) = 0 Then PushLong L, n, En(j).Target
    Next
    AddedList = n
End Function

' ---------- Перенумерация ----------

' Новый номер; 0 – источника больше нет
Private Function Res(ByVal n As Long, ByVal fresh As Boolean) As Long
    Res = n
    If n >= DEAD Or n = BAD Then
        Res = 0
    ElseIf n >= NOWP Then
        Res = n - NOWP
    ElseIf fresh Then
        If n <= ShTop Then If Sh(n) > 0 Then Res = Sh(n)
    ElseIf n >= 1 And n <= MapTop Then
        If MapHas(n) And Not Ambig(n) Then Res = MapTo(n)
    End If
End Function

Private Function IsPlain(ByRef e As TItem) As Boolean
    IsPlain = e.Tail = "" And IsBlank(e.Pre)
End Function

Private Function EndOf(ByRef e As TItem) As Long
    EndOf = e.B
    If e.B = NONE Then EndOf = e.A
End Function

' 0 – без изменений, 1 – новая запись в out, 2 – в скобках ничего не осталось
Public Function Renumber(ByRef G As TGroup, ByVal fresh As Boolean, ByVal usual As String, ByRef out As String) As Long
    Dim i As Long, j As Long, k As Long, n As Long, r As Long, sep As String, touched As Boolean, same As Boolean
    Dim H As TGroup, M As TGroup, e As TItem, got() As Long, ng As Long, a As Long, b As Long, wasUp As Boolean, up As Boolean, last As Long, pre As String, drop As Boolean, first As Boolean
    ReDim H.It(1 To 8): ReDim M.It(1 To 8)
    For i = 1 To G.N
        If sep = "" Then If InStr(G.It(i).Sep, ",") > 0 Or InStr(G.It(i).Sep, ";") > 0 Then sep = G.It(i).Sep
    Next
    If sep = "" Then sep = usual
    For i = 1 To G.N
        e = G.It(i)
        If e.B = NONE Then
            r = Res(e.A, fresh)
            If r <> e.DA Or e.DB <> NONE Then touched = True
            If r > 0 Then e.A = r: PushItem H, e
        Else
            ng = 0: ReDim got(1 To 16): same = True
            For n = e.A To e.B
                r = Res(n, fresh)
                If r <> e.DA + n - e.A Then same = False
                If r > 0 Then
                    k = ng
                    Do While k > 0
                        If got(k) <= r Then Exit Do
                        k = k - 1
                    Loop
                    drop = False
                    If k > 0 Then drop = got(k) = r
                    If Not drop Then
                        PushLong got, ng, r
                        For j = ng To k + 2 Step -1
                            got(j) = got(j - 1)
                        Next
                        got(k + 1) = r
                    End If
                End If
            Next
            If same And e.DA + e.B - e.A = e.DB Then
                e.B = e.DB: e.A = e.DA
                PushItem H, e
            Else
                touched = True
                k = 1: first = True
                Do While k <= ng
                    a = got(k): b = a
                    Do While k < ng
                        If got(k + 1) <> b + 1 Then Exit Do
                        k = k + 1: b = got(k)
                    Loop
                    k = k + 1
                    e = G.It(i)
                    If Not first Then e.Sep = sep: e.Pre = ""
                    first = False
                    e.A = a: e.B = b
                    If k <= ng Then e.Tail = ""
                    If a = b Then e.B = NONE
                    If b = a + 1 And G.It(i).B > G.It(i).A + 1 Then
                        e.B = NONE: e.Tail = ""
                        PushItem H, e
                        e.A = b: e.Sep = sep: e.Pre = ""
                        If k > ng Then e.Tail = G.It(i).Tail
                    End If
                    PushItem H, e
                Loop
            End If
        End If
    Next
    If Not touched Then Exit Function
    If H.N = 0 Then Renumber = 2: Exit Function
    If Not IsBlank(G.It(1).Pre) And IsBlank(H.It(1).Pre) Then H.It(1).Pre = G.It(1).Pre
    ' были по возрастанию – пусть и остаются
    wasUp = True: last = 0
    For i = 1 To G.N
        If G.It(i).DA <> BAD Then
            If G.It(i).DA < last Then wasUp = False
            last = G.It(i).DA
        End If
    Next
    up = True
    For i = 2 To H.N
        If H.It(i).A < H.It(i - 1).A Then up = False
    Next
    If wasUp And Not up Then
        pre = H.It(1).Pre
        H.It(1).Pre = ""
        For i = 2 To H.N
            e = H.It(i): j = i - 1
            Do While j > 0
                If H.It(j).A <= e.A Then Exit Do
                H.It(j + 1) = H.It(j): j = j - 1
            Loop
            H.It(j + 1) = e
        Next
        For i = 1 To H.N
            H.It(i).Sep = sep
        Next
        If H.It(1).Pre = "" Then H.It(1).Pre = pre
    End If
    ' повторы и «4–6, 7» → «4–7»
    For i = 1 To H.N
        e = H.It(i)
        drop = False
        If IsPlain(e) And e.B = NONE Then
            For j = 1 To H.N
                If j <> i And e.A >= H.It(j).A And e.A <= EndOf(H.It(j)) Then
                    If H.It(j).B <> NONE Or j < i Or Not IsPlain(H.It(j)) Then drop = True
                End If
            Next
        End If
        If Not drop Then
            If M.N > 0 Then
                If IsPlain(e) And M.It(M.N).Tail = "" And (e.B <> NONE Or M.It(M.N).B <> NONE) And e.A = EndOf(M.It(M.N)) + 1 Then
                    If M.It(M.N).Dash = "" Then M.It(M.N).Dash = e.Dash
                    M.It(M.N).B = EndOf(e)
                    drop = True
                End If
            End If
            If Not drop Then PushItem M, e
        End If
    Next
    out = GroupText(M, sep, G.Rest)
    Renumber = 1
End Function

Public Function GroupText(ByRef G As TGroup, ByVal sep As String, ByVal rest As String) As String
    Dim i As Long, s As String
    s = "["
    For i = 1 To G.N
        If i > 1 Then If G.It(i).Sep = "" Then s = s & sep Else s = s & G.It(i).Sep
        s = s & G.It(i).Pre & G.It(i).A
        If G.It(i).B <> NONE Then
            If G.It(i).Dash = "" Then s = s & "–" Else s = s & G.It(i).Dash
            s = s & G.It(i).B
        End If
        s = s & G.It(i).Tail
    Next
    GroupText = s & rest & "]"
End Function

Public Function UsualSep() As String
    Dim i As Long, j As Long, comma As Long, semi As Long
    For i = 1 To NC
        For j = 2 To Ci(i).G.N
            If InStr(Ci(i).G.It(j).Sep, ";") > 0 Then semi = semi + 1
            If InStr(Ci(i).G.It(j).Sep, ",") > 0 Then comma = comma + 1
        Next
    Next
    If semi > comma Then UsualSep = "; " Else UsualSep = ", "
End Function

' Живая ссылка сама знает свой источник: переводим её номера в прежнюю нумерацию
Private Function Place(ByVal n As Long, ByVal m As String) As Long
    Dim x As Long
    Place = n
    If m <> "" Then
        x = Idx(OldMark, m)
        If x > 0 Then Place = x: Exit Function
        x = Idx(NowMark, m)
        If x > 0 Then Place = NOWP + x Else Place = DEAD
    ElseIf n = BAD Then
        Place = DEAD
    End If
End Function

Private Sub Frame(ByRef G As TGroup)
    Dim i As Long, a As Long, b As Long, ok As Boolean
    For i = 1 To G.N
        With G.It(i)
            .A = Place(.DA, .MA)
            If .DB <> NONE Then
                .B = Place(.DB, .MB)
                ok = .B > .A And .B - .A < 1000 And .A < DEAD And .B < DEAD
                If Not ok Then
                    ' концы диапазона из разных списков: считаем по нынешнему
                    a = Idx(NowMark, .MA): b = Idx(NowMark, .MB)
                    If a > 0 And b > a Then
                        .A = NOWP + a: .B = NOWP + b
                    Else
                        .B = NONE
                        If a > 0 Then
                            .A = NOWP + a
                        ElseIf b > 0 Then
                            .A = NOWP + b
                        Else
                            .A = DEAD
                        End If
                    End If
                End If
            End If
        End With
    Next
End Sub

' ---------- Какие ссылки набрали уже после изменения списка ----------

Private Sub FindFresh(ByRef fresh() As Boolean)
    Dim ix() As Long, m As Long, n As Long, i As Long, j As Long, a As Long, z As Long, dp() As Long, s As Long, v As Long
    ReDim fresh(1 To NC + 1)
    ReDim ix(1 To NC + 1)
    For i = 1 To NC
        If Ci(i).Story = 1 Then m = m + 1: ix(m) = i
    Next
    n = BCN
    If n = 0 Or m = 0 Then Exit Sub
    Do While a < n And a < m
        If BC(a + 1) <> Ci(ix(a + 1)).Raw Then Exit Do
        a = a + 1
    Loop
    Do While z < n - a And z < m - a
        If BC(n - z) <> Ci(ix(m - z)).Raw Then Exit Do
        z = z + 1
    Loop
    n = n - a - z: m = m - a - z
    If m = 0 Then Exit Sub
    If CDbl(n) * m > 4000000# Then Exit Sub
    ReDim dp(0 To n, 0 To m)
    For i = n - 1 To 0 Step -1
        For j = m - 1 To 0 Step -1
            v = dp(i + 1, j)
            If dp(i, j + 1) > v Then v = dp(i, j + 1)
            s = Score(a + i + 1, ix(a + j + 1))
            If s > 0 Then If dp(i + 1, j + 1) + s > v Then v = dp(i + 1, j + 1) + s
            dp(i, j) = v
        Next
    Next
    For j = 1 To m
        fresh(ix(a + j)) = True
    Next
    i = 0: j = 0
    Do While i < n And j < m
        s = Score(a + i + 1, ix(a + j + 1))
        If s > 0 And dp(i, j) = dp(i + 1, j + 1) + s Then
            fresh(ix(a + j + 1)) = False
            i = i + 1: j = j + 1
        ElseIf dp(i + 1, j) >= dp(i, j + 1) Then
            i = i + 1
        Else
            j = j + 1
        End If
    Loop
End Sub

Private Function Score(ByVal i As Long, ByVal k As Long) As Long
    If BC(i) <> Ci(k).Raw Then Exit Function
    Score = 2
    If BX(i) = Ci(k).Ctx Then Score = 3
End Function

' ---------- План правок ----------

Public Sub BuildPlan()
    Dim i As Long, j As Long, n As Long, k As Long, moved As Boolean, twin As Long, cc As New Collection
    Dim fresh() As Boolean, usual As String, G As TGroup, out As String, code As Long
    Dim mk() As String, e As TEdit, clean As TEdit
    NEd = 0: NCiteEd = 0: NListEd = 0: NRem = 0: NAdd = 0: NMerged = 0: NLost = 0: Checks = "": NDoubt = 0
    ReDim Ed(1 To NC + NE + 1)
    MatchUp
    Set OldMark = New Collection
    Set NowMark = New Collection
    MapTop = 0
    For i = 1 To NB
        If BN(i) > MapTop Then MapTop = BN(i)
        PutMarks OldMark, BM(i), BN(i)
    Next
    For i = 1 To NG
        If GN(i) > MapTop Then MapTop = GN(i)
    Next
    For j = 1 To NE
        PutMarks NowMark, En(j).Marks, En(j).Target
        Pin cc, KC(j), j
        If ToBase(j) = 0 Then NAdd = NAdd + 1
    Next
    ReDim MapHas(0 To MapTop): ReDim MapTo(0 To MapTop): ReDim Ambig(0 To MapTop)
    ReDim RemN(1 To MapTop + 1): ReDim RemT(1 To MapTop + 1): ReDim MerN(1 To NB + 1): ReDim MerT(1 To NB + 1)
    For i = 1 To NB
        n = BN(i): k = 0
        If ToCur(i) > 0 Then
            k = En(ToCur(i)).Target
        Else
            twin = Idx(cc, KB(i))      ' удалён один из двух одинаковых
            If twin > 0 Then
                k = En(twin).Target: NMerged = NMerged + 1: MerN(NMerged) = n: MerT(NMerged) = BT(i)
            Else
                NRem = NRem + 1: RemN(NRem) = n: RemT(NRem) = BT(i)
            End If
        End If
        If n > 0 Then
            If MapHas(n) And MapTo(n) <> k Then
                Ambig(n) = True
            Else
                MapHas(n) = True: MapTo(n) = k
            End If
        End If
    Next
    For n = 1 To MapTop
        If Not MapHas(n) Then MapHas(n) = True: NRem = NRem + 1: RemN(NRem) = n
        If MapTo(n) <> n Then moved = True
    Next
    PlanList
    ReDim fresh(1 To NC + 1)
    If moved Then FindFresh fresh
    usual = UsualSep()
    MarksNow mk
    For i = 1 To NC
        G = Ci(i).G
        If Ci(i).Live Or Ci(i).Broken Then Frame G: fresh(i) = False
        code = Renumber(G, fresh(i), usual, out)
        If code = 1 Then If out = Ci(i).Raw Then code = 0
        If code > 0 And Ci(i).Doubt Then
            NDoubt = NDoubt + 1
            Check i, "Не тронуто, похоже на интервал"
        ElseIf code > 0 Then
            e = clean
            e.IsCite = True
            e.Story = Ci(i).Story: e.P = Ci(i).P: e.At = Ci(i).At: e.Old = Ci(i).Raw
            e.Live = Ci(i).Live: e.Code = Ci(i).Code
            If code = 1 Then
                e.Want = out
                If e.Live Then FillMarks e, Ci(i).G, mk
            Else
                CutRange PT(Ci(i).P), e
                NLost = NLost + 1
                Check i, "Ссылка убрана, в ней был только этот источник"
            End If
            PushEdit e
            NCiteEd = NCiteEd + 1
        End If
    Next
End Sub

' Место, которое человеку стоит посмотреть самому
Private Sub Check(ByVal i As Long, ByVal why As String)
    Dim s As String
    s = Left$(PT(Ci(i).P), Ci(i).At - 1)
    If Len(s) > 90 Then s = "…" & Right$(s, 90)
    Checks = Checks & ChrW(R1) & "?" & why & ChrW(R2) & s & Ci(i).Raw
End Sub

' Что изменилось, одной записью для истории: дата, сколько исправлено, источники и места
Public Function PlanRecord() As String
    Dim s As String, i As Long, f As String, g As String
    f = ChrW(R1): g = ChrW(R2)
    s = Format(Now, "dd.mm.yyyy hh:nn") & f & NCiteEd & f & NListEd
    For i = 1 To NRem
        s = s & f & "-" & RemN(i) & g & RemT(i)
    Next
    For i = 1 To NMerged
        s = s & f & "=" & MerN(i) & g & MerT(i)
    Next
    For i = 1 To NRep
        s = s & f & "-" & BN(RepB(i)) & g & BT(RepB(i)) & f & "+" & En(RepC(i)).Target & g & Left$(En(RepC(i)).Text, WHOLE)
    Next
    For i = 1 To NE
        If ToBase(i) = 0 Then s = s & f & "+" & En(i).Target & g & Left$(En(i).Text, WHOLE)
    Next
    PlanRecord = s & Checks
End Function

' Какой закладкой пользоваться для источника: той, на которую уже ссылаются
Private Sub MarksNow(ByRef mk() As String)
    Dim i As Long, j As Long, used As New Collection
    For i = 1 To NC
        For j = 1 To Ci(i).G.N
            If Ci(i).G.It(j).MA <> "" Then Pin used, Ci(i).G.It(j).MA, 1
            If Ci(i).G.It(j).MB <> "" Then Pin used, Ci(i).G.It(j).MB, 1
        Next
    Next
    ReDim mk(0 To NE * 2 + MapTop + 1)
    For j = 1 To NE
        If En(j).Marks <> "" And En(j).Target <= UBound(mk) Then mk(En(j).Target) = BestMark(En(j).Marks, used)
    Next
End Sub

Private Function BestMark(ByVal marks As String, ByVal used As Collection) As String
    Dim a() As String, i As Long
    a = Split(marks, "|")
    For i = 0 To UBound(a)
        If a(i) <> "" Then
            If BestMark = "" Then BestMark = a(i)
            If Idx(used, a(i)) > 0 Then BestMark = a(i): Exit Function
        End If
    Next
End Function

Private Sub FillMarks(ByRef e As TEdit, ByRef was As TGroup, ByRef mk() As String)
    Dim G As TGroup, i As Long, a As String, b As String, x As Long
    If Not ParseGroup(e.Want, G) Then Exit Sub
    For i = 1 To G.N
        x = G.It(i).A
        If x <= UBound(mk) Then b = b & mk(x)
        b = b & "|"
        If G.It(i).B <> NONE Then
            x = G.It(i).B
            If x <= UBound(mk) Then b = b & mk(x)
            b = b & "|"
        End If
    Next
    For i = 1 To was.N
        If was.It(i).MA = "" Then a = a & "?|" Else a = a & was.It(i).MA & "|"
        If was.It(i).DB <> NONE Then If was.It(i).MB = "" Then a = a & "?|" Else a = a & was.It(i).MB & "|"
    Next
    e.Marks = b
    e.Same = a = b And Shape(e.Old) = Shape(e.Want)
End Sub

' Номера в самом списке, если они набраны руками
Private Sub PlanList()
    Dim i As Long, e As TEdit, clean As TEdit, s As Long, gap As String, t As String, a As Long
    ShTop = 0
    ReDim Sh(0 To 1)
    If Mode <> "manual" Then Exit Sub
    For i = 1 To NE
        If En(i).Printed > ShTop Then ShTop = En(i).Printed
        If En(i).Printed > 0 And s = 0 Then s = i
    Next
    ReDim Sh(0 To ShTop)
    For i = 1 To NE
        If En(i).Printed > 0 Then
            If Sh(En(i).Printed) = 0 Then Sh(En(i).Printed) = En(i).Target Else Sh(En(i).Printed) = -1
        End If
    Next
    t = PT(En(s).P)
    a = En(s).At + Len(En(s).Tok)
    gap = Mid$(t, a, EatSpaces(t, a) - a)
    If gap = "" Then gap = " "
    For i = 1 To NE
        If En(i).Printed <> En(i).Target Then
            e = clean
            e.Story = 1: e.P = En(i).P
            If En(i).Printed = 0 Then
                e.At = EatSpaces(PT(e.P), 1)
                e.Want = SwapNumber(En(s).Tok, En(i).Target) & gap
            Else
                e.At = En(i).At: e.Old = En(i).Tok
                e.Want = SwapNumber(En(i).Tok, En(i).Target)
            End If
            PushEdit e
            NListEd = NListEd + 1
        End If
    Next
End Sub

Private Function SwapNumber(ByRef tok As String, ByVal n As Long) As String
    Dim p As Long
    p = 1
    If Left$(tok, 1) = "[" Then p = 2
    SwapNumber = Left$(tok, p - 1) & n & Mid$(tok, EatDigits(tok, p))
End Function

' Ссылка исчезает целиком: с ней уходит лишний пробел, а в «1980 г. [5].» – и вторая точка
Private Sub CutRange(ByRef t As String, ByRef e As TEdit)
    Dim z As Long, before As Long, last As Long, after As Long
    z = e.At + Len(e.Old)
    before = Ch(t, e.At - 1)
    last = before
    If before = 32 Or before = 160 Then last = Ch(t, e.At - 2)
    If Ch(t, z) = 46 And Ch(t, z + 1) <> 46 Then
        If last = 46 Or last = &H2026& Or last = 33 Or last = 63 Then z = z + 1
    End If
    after = Ch(t, z)
    If (before = 32 Or before = 160) And (after = 0 Or IsSp(after) Or InStr(".,;:!?)»]", Mid$(t, z, 1)) > 0) Then
        e.At = e.At - 1
    ElseIf before = 0 And (after = 32 Or after = 160) Then
        z = z + 1
    End If
    e.Old = Mid$(t, e.At, z - e.At)
    e.Want = ""
End Sub

' ---------- Вставка ссылки ----------

' [5] + 12 → [5, 12]
Private Function AddTo(ByRef c As TCite, ByVal n As Long) As String
    Dim G As TGroup, L() As Long, k As Long, i As Long, j As Long, sep As String, hard As Boolean, e As TItem, x As TItem
    G = c.G
    k = NumbersOf(G, L)
    For i = 1 To k
        If L(i) = n Then Exit Function
    Next
    For i = 1 To G.N
        If sep = "" Then If InStr(G.It(i).Sep, ",") > 0 Or InStr(G.It(i).Sep, ";") > 0 Then sep = G.It(i).Sep
        If G.It(i).Tail <> "" Then hard = True
    Next
    If sep = "" Then If hard Then sep = "; " Else sep = UsualSep()
    For i = 1 To G.N
        If Not IsBlank(G.It(i).Pre) Then hard = True
    Next
    e.A = n: e.B = NONE
    PushItem G, e
    If Not hard Then
        j = G.N - 1
        Do While j > 0
            If G.It(j).A <= n Then Exit Do
            x = G.It(j): G.It(j) = G.It(j + 1): G.It(j + 1) = x
            j = j - 1
        Loop
    End If
    For i = 2 To G.N
        If G.It(i).Sep = "" Then G.It(i).Sep = sep
    Next
    AddTo = GroupText(G, sep, G.Rest)
End Function

' Закладка для источника, на который ещё никто не ссылался
Private Function NewMark(ByVal d As Document, ByVal k As Long) As String
    Dim i As Long, r As Range
    i = En(k).Target
    Do While d.Bookmarks.Exists("Nomerok_" & i)
        i = i + 1000
    Loop
    Set r = d.Range(PS(En(k).P), PS(En(k).P)).Paragraphs(1).Range
    r.End = r.End - 1
    d.Bookmarks.Add "Nomerok_" & i, r
    NewMark = "Nomerok_" & i
End Function

' Ставит номер источника туда, где курсор. Возвращает, что сказать человеку; "" – всё получилось
Public Function InsertCite(ByVal d As Document, ByVal k As Long) As String
    Dim r As Range, st0 As Long, i As Long, a As Long, b As Long, e As TEdit, clean As TEdit, mk() As String, code As String, hit As Long
    Dim before As String, n As Long, ur As Object, bad As Long
    st0 = Selection.StoryType
    If st0 < 1 Or st0 > 3 Then InsertCite = "Поставьте курсор в текст.": Exit Function
    Set r = Selection.Range
    r.Collapse 0
    If st0 = 1 And r.Start >= RgFrom And r.Start < RgTo Then InsertCite = "Поставьте курсор в текст.": Exit Function
    n = En(k).Target
    For i = 1 To NC
        If code = "" Then code = Ci(i).Code
        If Ci(i).Story = st0 And hit = 0 Then
            a = DocPos(st0, PS(Ci(i).P), Ci(i).At)
            b = DocPos(st0, PS(Ci(i).P), Ci(i).At + Len(Ci(i).Raw) - 1) + 1
            If r.Start > a And r.Start <= b Then hit = i
        End If
    Next
    bad = -1
    Set ur = Application.UndoRecord
    ur.StartCustomRecord "Номерок"
    If code <> "" And En(k).Marks = "" Then En(k).Marks = "|" & NewMark(d, k) & "|"
    MarksNow mk
    e = clean
    e.Story = st0
    e.IsCite = True
    NEd = 0: NEm = 0
    ReDim Ed(1 To 1)
    If hit > 0 Then
        e.Want = AddTo(Ci(hit), n)
        If e.Want = "" Then
            ur.EndCustomRecord
            InsertCite = "Источник " & n & " уже есть: " & Ci(hit).Raw
            Exit Function
        End If
        e.P = Ci(hit).P: e.At = Ci(hit).At: e.Old = Ci(hit).Raw
        e.Live = Ci(hit).Live: e.Code = Ci(hit).Code
        If e.Live Then FillMarks e, Ci(hit).G, mk
        PushEdit e
        On Error Resume Next
        bad = ApplyEdits(d)
    Else
        If r.Start > 0 Then before = Spot(d, st0, r.Paragraphs(1).Range.Start, r.Start).Text
        e.Want = "[" & n & "]"
        If before <> "" Then
            a = Ch(before, Len(before))
            If Not (IsSp(a) Or a = 40 Or a = 171) Then e.Want = " " & e.Want
        End If
        On Error Resume Next
        a = r.Start
        r.InsertAfter e.Want
        b = a + Len(e.Want)
        If Spot(d, st0, a, b).Text = e.Want Then bad = 0
        If bad = 0 And code <> "" And mk(n) <> "" Then
            e.Live = True: e.Code = code: e.Marks = mk(n) & "|"
            a = b - Len("[" & n & "]")
            e.Want = "[" & n & "]"
            Rebuild d, Spot(d, st0, a, b), e
            b = Spot(d, st0, a, a).Paragraphs(1).Range.End
            If InStr(Spot(d, st0, a, b).Text, e.Want) <> 1 Then bad = 1
            If bad = 0 Then b = Spot(d, st0, a + 1, b).Fields(1).Result.End + 2
        End If
        If bad = 0 Then Spot(d, st0, b, b).Select
    End If
    ur.EndCustomRecord
    If bad <> 0 Then
        d.Undo 1
        InsertCite = "Не получилось, документ не изменён."
    End If
End Function
