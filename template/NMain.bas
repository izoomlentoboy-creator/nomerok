Option Explicit
' Кнопки, слежение за открытыми документами и вопросы человеку.

#If Mac Then
#Else
Private Declare PtrSafe Function MessageBoxW Lib "user32" (ByVal hWnd As LongPtr, ByVal lpText As LongPtr, ByVal lpCaption As LongPtr, ByVal uType As Long) As Long
Private Declare PtrSafe Function GetActiveWindow Lib "user32" () As LongPtr
#End If

Private Const PACE As Long = 3          ' секунд между проверками
Private Const BASEVAR As String = "NomerokBase"
Private Const LOGVAR As String = "NomerokLog"
Private Const OFFVAR As String = "NomerokOff"

Private Type TMem
    Key As String
    Has As Boolean          ' прежний список запомнен
    Base As String
    No As String            ' об этом уже спрашивали или решили не спрашивать
    Rg As Range             ' где список
    AtEnd As Boolean
    Seen As String          ' каким список был при последнем чтении
    Last As String
    Since As Date           ' когда заметили изменение
    Size As Long
    Tried As Long
    TriedAt As Date
    BackBase As String      ' последнее исправление, на случай отмены
    BackWas As String
    BackNow As String
    BackSize As Long
End Type

Private Mem() As TMem, NMem As Long
Private Busy As Boolean, Due As Date, Beat As Date, Looked As Date, Docs As Long
Private Hook As NWatch

' ---------- Запуск ----------

Public Sub AutoExec()
    StartUp
End Sub

Public Sub RibbonLoaded(ByVal ribbon As Object)
    StartUp
End Sub

Private Sub StartUp()
    On Error Resume Next
    Busy = False
    HookUp
    Arm
    ThisDocument.Saved = True
End Sub

Private Sub HookUp()
    On Error Resume Next
    If Not Hook Is Nothing Then Exit Sub
    Set Hook = New NWatch
    Set Hook.App = Application
End Sub

Private Sub Arm()
    On Error Resume Next
    Due = Now + TimeSerial(0, 0, PACE)
    Application.OnTime Due, "Nomerok.NMain.Tick"
End Sub

' Зовут события Word. Если таймер работает, делать нечего; если молчит, смотрим сами
Public Sub Revive()
    On Error Resume Next
    If Busy Then Exit Sub
    If Now < Beat + TimeSerial(0, 0, PACE * 4) Or Now = Looked Then Exit Sub
    Looked = Now
    Busy = True
    Glance True
    Busy = False
    Application.ScreenUpdating = True
    If Now > Due + TimeSerial(0, 0, PACE * 4) Then Arm
End Sub

Public Sub Tick()
    On Error Resume Next
    Beat = Now
    HookUp
    If Not Busy Then
        Busy = True
        Glance False
        Busy = False
    End If
    Application.ScreenUpdating = True
    ' Word не должен спрашивать, сохранить ли сам шаблон
    If Not ThisDocument.Saved Then ThisDocument.Saved = True
    Beat = Now
    Arm
End Sub

' ---------- Память об открытых документах ----------

Private Function MemOf(ByVal d As Document) As Long
    Dim i As Long, clean As TMem
    For i = 1 To NMem
        If Mem(i).Key = d.FullName Then MemOf = i: Exit Function
    Next
    NMem = NMem + 1
    ReDim Preserve Mem(1 To NMem)
    Mem(NMem) = clean
    Mem(NMem).Key = d.FullName
    MemOf = NMem
End Function

Private Sub Prune()
    Dim i As Long, k As Long, d As Document, alive As Boolean
    For i = 1 To NMem
        alive = False
        For Each d In Documents
            If d.FullName = Mem(i).Key Then alive = True
        Next
        If alive Then
            k = k + 1
            If k < i Then Mem(k) = Mem(i)
        End If
    Next
    NMem = k
    If k > 0 Then ReDim Preserve Mem(1 To k)
End Sub

Public Sub Forget(ByVal d As Document)
    Dim i As Long, clean As TMem
    On Error Resume Next
    For i = 1 To NMem
        If Mem(i).Key = d.FullName Then Mem(i) = clean: Mem(i).Key = d.FullName
    Next
End Sub

' Список изменили, а спросить ещё не успели: прежний список уходит в файл вместе с документом
Public Sub Saving(ByVal d As Document)
    Dim i As Long
    On Error Resume Next
    If Busy Then Exit Sub
    For i = 1 To NMem
        If Mem(i).Key = d.FullName And Mem(i).Has Then
            If Not Mem(i).Rg Is Nothing Then If Stamp(d, i) <> Mem(i).Seen Then StoreVar d, BASEVAR, "?" & Mem(i).Base
        End If
    Next
End Sub

Private Function LoadVar(ByVal d As Document, ByVal stem As String) As String
    Dim i As Long, s As String
    If d.Variables.Count = 0 Then Exit Function
    On Error GoTo Done
    For i = 1 To 400
        s = d.Variables(stem & i).Value
        LoadVar = LoadVar & s
    Next
Done:
End Function

Private Sub StoreVar(ByVal d As Document, ByVal stem As String, ByVal s As String)
    Dim i As Long, k As Long
    If LoadVar(d, stem) = s Then Exit Sub
    On Error Resume Next
    For i = d.Variables.Count To 1 Step -1
        If Left$(d.Variables(i).Name, Len(stem)) = stem Then d.Variables(i).Delete
    Next
    Do While Len(s) > 0
        k = k + 1
        d.Variables.Add stem & k, Left$(s, 30000)
        s = Mid$(s, 30001)
    Loop
End Sub

Private Sub AddLog(ByVal d As Document, ByVal s As String)
    Dim was As String
    was = LoadVar(d, LOGVAR)
    If was <> "" Then was = was & ChrW(&HE000&)
    StoreVar d, LOGVAR, was & s
End Sub

' ---------- Слежение ----------

Private Function Stamp(ByVal d As Document, ByVal i As Long) As String
    If Mem(i).AtEnd Then Mem(i).Rg.End = d.Content.End
    Stamp = Mem(i).Rg.Text
    If d.Revisions.Count > 0 Then Stamp = Stamp & Mem(i).Rg.Revisions.Count
End Function

Private Function Secs(ByVal t As Date) As Double
    Secs = (Now - t) * 86400
End Function

Private Sub Glance(ByVal byEvent As Boolean)
    Dim d As Document, i As Long, n As Long, s As String, need As Double
    If Documents.Count <> Docs Then Docs = Documents.Count: Prune
    If Documents.Count = 0 Then Exit Sub
    Set d = ActiveDocument
    If d.ProtectionType <> -1 Or d.ReadOnly Then Exit Sub
    i = MemOf(d)
    n = d.Content.End
    need = 2.5
    If Mem(i).Rg Is Nothing Then
        If n = Mem(i).Tried Then Exit Sub
        If n <> Mem(i).Size Then Mem(i).Size = n: Mem(i).Since = Now
        If Mem(i).Tried > 0 And Secs(Mem(i).TriedAt) < 15 Then Exit Sub
        If byEvent And Not Mem(i).Has Then need = 0
        If Secs(Mem(i).Since) < need Then Exit Sub
        Mem(i).Tried = n
        Mem(i).TriedAt = Now
        If Mem(i).Has = False And InStr(d.Content.Text, "[") = 0 Then Exit Sub
        If LoadVar(d, OFFVAR) <> "" Then Exit Sub
    Else
        s = Stamp(d, i)
        If s <> Mem(i).Last Then Mem(i).Last = s: Mem(i).Since = Now
        If n <> Mem(i).Size Then
            Mem(i).Size = n
            If n = Mem(i).BackSize And s = Mem(i).Seen Then Mem(i).Seen = ""
        End If
        If s = Mem(i).Seen Then Exit Sub
        If StillTyping(d, i) Then
            need = 14
        ElseIf byEvent Then
            If OutOfList(i) Then need = 0 Else need = 6
        End If
        If Secs(Mem(i).Since) < need Then Exit Sub
    End If
    If Not ReadAll(d, i) Then Exit Sub
    If Settled(d, i) Then Exit Sub
    If Sign() = Mem(i).No Then Exit Sub
    If Strange() Then Exit Sub
    If Not InFront() Then Mem(i).Seen = "": Exit Sub
    Mem(i).No = Sign()
    If Ask(Question()) Then Repair d, i Else StoreVar d, BASEVAR, "-" & Mem(i).Base
End Sub

Private Function OutOfList(ByVal i As Long) As Boolean
    OutOfList = Selection.StoryType <> 1 Or Selection.Start < Mem(i).Rg.Start Or Selection.Start > Mem(i).Rg.End
End Function

' Курсор на пустой строке списка или в источнике, которого раньше не было: человек ещё пишет
Private Function StillTyping(ByVal d As Document, ByVal i As Long) As Boolean
    Dim p As Paragraph, t As String
    If OutOfList(i) Then Exit Function
    Set p = Selection.Paragraphs(1)
    t = TrimAll(p.Range.Text)
    If t = "" Then StillTyping = True: Exit Function
    StillTyping = InStr(Mem(i).Seen, t) = 0
End Function

' Читает документ целиком и сверяет список с прежним. False: сверять нечего
Private Function ReadAll(ByVal d As Document, ByVal i As Long) As Boolean
    Dim was As Boolean, s As String, q As String
    was = d.Saved
    ReadDoc d
    Mem(i).Size = d.Content.End
    Set Mem(i).Rg = Nothing
    If Manager = "" Then
        If FindRegion(d) Then
            ReadEntries d
            If NE > 0 Then
                ReadCites
                Set Mem(i).Rg = d.Range(RgFrom, RgTo)
                Mem(i).AtEnd = RgB > NM
                Mem(i).Seen = Stamp(d, i)
                Mem(i).Last = Mem(i).Seen
                If Mem(i).BackBase <> "" Then
                    s = Trail()
                    If s = Mem(i).BackWas And s <> Mem(i).BackNow Then
                        Mem(i).Base = Mem(i).BackBase      ' исправление отменили
                        Mem(i).BackBase = ""
                        AddLog d, Format(Now, "dd.mm.yyyy hh:nn") & ChrW(&HE001&) & "-1" & ChrW(&HE001&) & "0"
                        UnpackBase Mem(i).Base
                        BuildPlan
                        Mem(i).No = Sign()
                    End If
                End If
                If Mem(i).Has Then
                    UnpackBase Mem(i).Base
                    BuildPlan
                Else
                    s = LoadVar(d, BASEVAR)
                    q = Left$(s, 1)
                    If s <> "" Then UnpackBase Mid$(s, 2) Else TakeBase True
                    Mem(i).Base = PackBase()
                    Mem(i).Has = True
                    BuildPlan
                    If q <> "?" Then Mem(i).No = Sign()
                End If
                ReadAll = True
            End If
        End If
    End If
    If was Then If Not d.Saved Then d.Saved = True
End Function

Private Function Trail() As String
    Dim a() As String, i As Long
    ReDim a(0 To NC)
    For i = 1 To NC
        a(i) = Ci(i).Raw
    Next
    Trail = Join(a, "|")
End Function

' Исправлять нечего: запоминаем список в нынешнем виде
Private Function Settled(ByVal d As Document, ByVal i As Long) As Boolean
    Dim L() As Long
    If NEd > 0 Or NDoubt > 0 Or Strange() Then Exit Function
    If NEm > 0 Then If NRem > 0 Or NListEd > 0 Then Exit Function
    If NRem + NMerged + NRep > 0 Or AddedList(L) > 0 Then AddLog d, PlanRecord()
    Remember d, i
    Settled = True
End Function

Private Sub Remember(ByVal d As Document, ByVal i As Long)
    TakeBase False
    Mem(i).Base = PackBase()
    Mem(i).Has = True
    Mem(i).No = ""
    If LoadVar(d, BASEVAR) <> "" Then StoreVar d, BASEVAR, ""
End Sub

' Пропало больше половины списка: его, скорее всего, переносят или заменяют
Private Function Strange() As Boolean
    Strange = NB >= 6 And NRem > NB \ 2
End Function

' ---------- Исправление ----------

Private Sub Repair(ByVal d As Document, ByVal i As Long)
    Dim ur As Object, bad As Long, was As String, old As String, size As Long, rec As String, s As String, look As Long
    was = Trail(): old = Mem(i).Base: size = Mem(i).Size
    rec = PlanRecord(): look = NLost + NDoubt
    If NCiteEd > 0 Then s = "Исправлено ссылок: " & NCiteEd & "."
    If NListEd > 0 Then s = s & Glue(s) & "Номеров в списке: " & NListEd & "."
    If s = "" Then s = "Готово."
    Application.ScreenUpdating = False
    Set ur = Application.UndoRecord
    ur.StartCustomRecord "Номерок"
    bad = -1
    On Error Resume Next
    bad = ApplyEdits(d)
    On Error GoTo 0
    ur.EndCustomRecord
    If bad <> 0 Then d.Undo 1
    Application.ScreenUpdating = True
    If bad = 0 Then
        ReadDoc d
        If FindRegion(d) Then ReadEntries d: ReadCites
        Remember d, i
        AddLog d, rec
        Mem(i).BackBase = old: Mem(i).BackWas = was: Mem(i).BackNow = Trail(): Mem(i).BackSize = size
        Mem(i).Size = d.Content.End
        Set Mem(i).Rg = d.Range(RgFrom, RgTo)
        Mem(i).AtEnd = RgB > NM
        If look > 0 Then s = s & vbCr & "Проверьте места: " & look & " (кнопка «История»)."
        Tell s & vbCr & "Отменить: " & UndoKey() & "."
    Else
        Tell "Не получилось, документ не изменён." & vbCr & "Откройте его заново и повторите."
    End If
    Mem(i).Seen = Stamp(d, i): Mem(i).Last = Mem(i).Seen
End Sub

Private Function UndoKey() As String
#If Mac Then
    UndoKey = "Command+Z"
#Else
    UndoKey = "Ctrl+Z"
#End If
End Function

' ---------- Слова ----------

Private Function Count(ByVal n As Long, ByVal one As String, ByVal few As String, ByVal many As String) As String
    Dim w As String
    w = many
    If n Mod 100 < 11 Or n Mod 100 > 14 Then
        If n Mod 10 = 1 Then w = one
        If n Mod 10 >= 2 And n Mod 10 <= 4 Then w = few
    End If
    Count = n & " " & w
End Function

' 5, 6, 7, 12 → «5–7, 12»
Private Function Spans(ByRef L() As Long, ByVal n As Long) As String
    Dim i As Long, a As Long
    i = 1
    Do While i <= n
        a = i
        Do While i < n
            If L(i + 1) <> L(i) + 1 Then Exit Do
            i = i + 1
        Loop
        If Spans <> "" Then Spans = Spans & ", "
        Spans = Spans & L(a)
        If i = a + 1 Then Spans = Spans & ", " & L(i)
        If i > a + 1 Then Spans = Spans & "–" & L(i)
        i = i + 1
        If Len(Spans) > 120 And i <= n Then Spans = Spans & "…": Exit Function
    Loop
End Function

Private Function Brief(ByVal s As String, ByVal n As Long) As String
    Brief = s
    If Len(s) > n Then Brief = Left$(s, n) & "…"
End Function

Private Function Question() As String
    Dim s As String, w As String, L() As Long, n As Long, i As Long
    ReDim L(1 To 8)
    For i = 1 To NRem
        PushLong L, n, RemN(i)
    Next
    For i = 1 To NMerged
        PushLong L, n, MerN(i)
    Next
    If n = 1 Then
        If NRem = 1 Then w = RemT(1) Else w = MerT(1)
        s = "Удалён источник " & L(1)
        If w <> "" Then s = s & ":" & vbCr & Brief(w, 100) Else s = s & "."
    ElseIf n > 1 Then
        s = "Удалены источники " & Spans(L, n) & "."
    End If
    n = AddedList(L)
    If n = 1 Then s = s & Glue(s) & "Добавлен источник " & L(1) & "."
    If n > 1 Then s = s & Glue(s) & "Добавлены источники " & Spans(L, n) & "."
    If s = "" Then If NCiteEd > 0 Then s = "Номера ссылок не совпадают со списком." Else s = "Номера в списке идут не по порядку."
    If NCiteEd > 0 Then
        w = "Исправить " & Count(NCiteEd, "ссылку", "ссылки", "ссылок") & "?"
    ElseIf NListEd > 0 Then
        w = "Исправить номера в списке?"
    Else
        w = "Убрать пустую строку в списке?"
    End If
    Question = s & vbCr & vbCr & w
End Function

Private Function Glue(ByRef s As String) As String
    If s <> "" Then Glue = vbCr
End Function

' ---------- Окна ----------

Private Function InFront() As Boolean
#If Mac Then
    InFront = True
#Else
    InFront = GetActiveWindow() <> 0
#End If
End Function

Private Function Box(ByVal text As String, ByVal kind As Long) As Long
    Dim title As String
    title = "Номерок"
#If Mac Then
    Box = MsgBox(text, kind, title)
#Else
    text = Replace(text, vbCr, vbCrLf)
    Box = MessageBoxW(GetActiveWindow(), StrPtr(text), StrPtr(title), kind Or &H10000)
#End If
End Function

' В русском Word для Mac «Да» и «Нет» подписаны по-испански, а «OK» понятно на любом языке
Private Function Ask(ByVal text As String) As Boolean
#If Mac Then
    Ask = Box(text, 1 + 32) = 1
#Else
    Ask = Box(text, 4 + 32) = 6
#End If
End Function

Private Sub Tell(ByVal text As String)
    Box text, 64
End Sub

' ---------- Кнопки ----------

Private Function Ready(ByRef d As Document) As Boolean
    If Documents.Count = 0 Then Tell "Откройте документ.": Exit Function
    Set d = ActiveDocument
    If d.ProtectionType <> -1 Then Tell "Документ защищён от изменений.": Exit Function
    Ready = True
End Function

Private Sub Sorry(ByVal n As Long, ByVal text As String)
    Busy = False
    Application.ScreenUpdating = True
    Tell "Не получилось: " & text & " (" & n & ")."
End Sub

Private Sub NoList()
    If Manager = "Word" Then
        Tell "Номера в этом документе ведёт сам Word."
    ElseIf Manager <> "" Then
        Tell "Номера в этом документе ведёт " & Manager & "."
    Else
        Tell "Не найден раздел «Список литературы»."
    End If
End Sub

Public Sub FixClick(ByVal control As Object)
    Dim d As Document
    On Error GoTo Oops
    Busy = True
    If Ready(d) Then Press d
    Busy = False
    Revive
    Exit Sub
Oops:
    Sorry Err.Number, Err.Description
End Sub

Private Sub Press(ByVal d As Document)
    Dim i As Long, bad As Long, s As String, L() As Long, n As Long
    i = MemOf(d)
    If Not ReadAll(d, i) Then NoList: Exit Sub
    If Strange() Then
        If Ask("Не найдено прежних источников: " & NRem & " из " & NB & "." & vbCr & vbCr & "Запомнить новый список?") Then AddLog d, PlanRecord(): Remember d, i
        Exit Sub
    End If
    If NEd > 0 Or NEm > 0 Then
        Mem(i).No = Sign()
        If Ask(Question()) Then Repair d, i Else StoreVar d, BASEVAR, "-" & Mem(i).Base
        Exit Sub
    End If
    If Not Settled(d, i) Then Remember d, i
    s = Report(bad)
    If bad = 0 Then Tell s: Exit Sub
    ' Номеров больше, чем источников: скорее всего, источник удалили без «Номерка»
    n = AskNumbers(s & vbCr & vbCr & "Если источник удалили раньше, введите его прежний номер:", L)
    If n = 0 Then Exit Sub
    ShiftBase L, n
    Mem(i).Base = PackBase()
    BuildPlan
    If NEd = 0 Then
        Tell "Исправлять нечего."
        Remember d, i
    ElseIf Ask(Question()) Then
        Repair d, i
    Else
        Remember d, i
    End If
End Sub

Private Function AskNumbers(ByVal text As String, ByRef L() As Long) As Long
    Dim s As String, p As Long, q As Long, n As Long
    s = InputBox(text, "Номерок")
    ReDim L(1 To 8)
    p = 1
    Do While p <= Len(s)
        If IsDig(Ch(s, p)) Then
            q = EatDigits(s, p)
            If q - p < 5 Then If CLng(Mid$(s, p, q - p)) > 0 Then PushLong L, n, CLng(Mid$(s, p, q - p))
            p = q
        Else
            p = p + 1
        End If
    Loop
    AskNumbers = n
End Function

Private Function Report(ByRef bad As Long) As String
    Dim s As String, i As Long, j As Long, k As Long, n As Long, cites As Long, L() As Long, used() As Boolean, badText As String
    Dim free() As Long, nf As Long, met As New Collection, key As String, twins As String, x As Long
    ReDim used(0 To NE + 1)
    bad = 0
    For i = 1 To NC
        If Not Ci(i).Doubt Then
            cites = cites + 1
            n = NumbersOf(Ci(i).G, L)
            k = 0
            For j = 1 To n
                If L(j) <= NE Then used(L(j)) = True Else k = 1
            Next
            If k = 1 Then
                bad = bad + 1
                If bad = 1 Then badText = Ci(i).Raw
                If bad = 2 Or bad = 3 Then badText = badText & ", " & Ci(i).Raw
                If bad = 4 Then badText = badText & "…"
            End If
        End If
    Next
    s = Count(NE, "источник", "источника", "источников") & ", " & Count(cites, "ссылка", "ссылки", "ссылок") & "."
    ReDim free(1 To NE)
    For j = 1 To NE
        If En(j).Target <= NE Then If Not used(En(j).Target) Then nf = nf + 1: free(nf) = En(j).Target
        key = Norm(En(j).Text)
        x = 0
        On Error Resume Next
        x = met("k" & key)
        If x = 0 Then met.Add En(j).Target, "k" & key
        On Error GoTo 0
        If x > 0 And Len(twins) < 100 Then
            If twins <> "" Then twins = twins & "; "
            twins = twins & x & " и " & En(j).Target
        End If
    Next
    If bad = 0 Then s = s & " Ошибок нет."
    If bad > 0 Then s = s & vbCr & "Таких номеров в списке нет: " & badText & "."
    If cites > 0 And nf > 0 Then s = s & vbCr & "Нет ссылок на источники: " & Spans(free, nf) & "."
    If twins <> "" Then s = s & vbCr & "Повторы в списке: " & twins & "."
    Report = s
End Function

Public Sub InsertClick(ByVal control As Object)
    Dim d As Document, i As Long, j As Long, k As Long, s As String, q() As String, hits() As Long, n As Long, t As String, ok As Boolean, menu As String
    On Error GoTo Oops
    Busy = True
    If Ready(d) Then
        i = MemOf(d)
        If Not ReadAll(d, i) Then
            NoList
        ElseIf NEd > 0 And Not Strange() Then
            Tell "Сначала нажмите «Исправить номера»."
        Else
            s = InputBox("Фамилия, слово из названия или номер:", "Номерок")
            If Norm(s) <> "" Then
                q = Split(Norm(s), " ")
                ReDim hits(1 To 8)
                For j = 1 To NE
                    t = " " & En(j).Target & " " & Norm(En(j).Text)
                    ok = True
                    For k = 0 To UBound(q)
                        If InStr(t, " " & q(k)) = 0 Then ok = False
                    Next
                    If UBound(q) = 0 And q(0) = CStr(En(j).Target) Then n = 1: hits(1) = j: Exit For
                    If ok Then PushLong hits, n, j
                Next
                k = 0
                If n = 1 Then
                    k = hits(1)
                ElseIf n > 1 Then
                    For j = 1 To n
                        If j <= 9 Then menu = menu & En(hits(j)).Target & ".  " & Brief(En(hits(j)).Text, 75) & vbCr
                    Next
                    If n > 9 Then menu = menu & "…" & vbCr
                    s = InputBox(menu & vbCr & "Номер источника:", "Номерок", CStr(En(hits(1)).Target))
                    For j = 1 To NE
                        If CStr(En(j).Target) = TrimAll(s) Then k = j
                    Next
                End If
                s = ""
                If n = 0 Then s = "Такого источника нет."
                If k > 0 Then s = InsertCite(d, k)
                If s <> "" Then Tell s
                Mem(i).Has = False
                If ReadAll(d, i) Then Remember d, i
            End If
        End If
    End If
    Busy = False
    Revive
    Exit Sub
Oops:
    Sorry Err.Number, Err.Description
End Sub

Public Sub StoryClick(ByVal control As Object)
    Dim d As Document, i As Long, hist As String, late As String
    On Error GoTo Oops
    If Documents.Count = 0 Then Tell "Откройте документ.": Exit Sub
    Busy = True
    Set d = ActiveDocument
    i = MemOf(d)
    NE = 0
    If ReadAll(d, i) Then If Not Settled(d, i) And Not Strange() Then late = PlanRecord()
    hist = LoadVar(d, LOGVAR)
    If hist = "" And late = "" Then Tell "Изменений пока не было." Else ShowStory d, hist, late
    Busy = False
    Exit Sub
Oops:
    Sorry Err.Number, Err.Description
End Sub
