Option Explicit
' История: удалённые источники, добавленные источники, исправления. Открывается отдельным документом.

Private NG0 As Long, GoneN() As String, GoneT() As String, GoneD() As String, GoneK() As Boolean
Private NN As Long, NewT() As String, NewD() As String
Private KN() As String

Private Function KeyOf(ByVal t As String) As String
    KeyOf = Norm(Left$(t, KEEP))
End Function

' Сколько раз источник стоит в списке сейчас
Private Function Times(ByVal t As String) As Long
    Dim i As Long, k As String
    k = KeyOf(t)
    For i = 1 To NE
        If KN(i) = k Then Times = Times + 1
    Next
End Function

' Номер, под которым источник стоит сейчас (после мелких правок тоже); 0 – его в списке нет
Private Function NowAt(ByVal t As String) As Long
    Dim i As Long, k As String
    k = KeyOf(t)
    For i = 1 To NE
        If KN(i) = k Then NowAt = En(i).Target: Exit Function
    Next
    For i = 1 To NE
        If Similar(KN(i), k) >= 0.8 Then NowAt = En(i).Target: Exit Function
    Next
End Function

Private Sub Collect(ByVal rec As String)
    Dim v() As String, w() As String, i As Long, j As Long, dt As String, c As String
    v = Split(rec, ChrW(&HE001&))
    dt = Left$(v(0), 10)
    For i = 3 To UBound(v)
        c = Left$(v(i), 1)
        w = Split(Mid$(v(i), 2), ChrW(&HE002&))
        If UBound(w) = 1 And c <> "?" Then
            If w(1) = "" Then w(1) = "Текст не сохранился"
            If c = "+" Then
                For j = 1 To NN
                    If KeyOf(NewT(j)) = KeyOf(w(1)) Then NewT(j) = ""
                Next
                NN = NN + 1
                ReDim Preserve NewT(1 To NN): ReDim Preserve NewD(1 To NN)
                NewT(NN) = w(1): NewD(NN) = dt
            Else
                For j = 1 To NG0
                    If KeyOf(GoneT(j)) = KeyOf(w(1)) And GoneK(j) = (c = "=") Then GoneT(j) = ""
                Next
                NG0 = NG0 + 1
                ReDim Preserve GoneN(1 To NG0): ReDim Preserve GoneT(1 To NG0): ReDim Preserve GoneD(1 To NG0): ReDim Preserve GoneK(1 To NG0)
                GoneN(NG0) = w(0): GoneT(NG0) = w(1): GoneD(NG0) = dt: GoneK(NG0) = c = "="
            End If
        End If
    Next
End Sub

Private Function Names(ByRef v() As String, ByVal mark As String, ByVal one As String, ByVal many As String) As String
    Dim i As Long, n As Long, s As String
    For i = 3 To UBound(v)
        If InStr(mark, Left$(v(i), 1)) > 0 Then
            n = n + 1
            If n > 1 Then s = s & ", "
            s = s & Split(Mid$(v(i), 2), ChrW(&HE002&))(0)
        End If
    Next
    If n = 1 Then Names = " " & one & " " & s & "."
    If n > 1 Then Names = " " & many & " " & s & "."
End Function

Private Function Entry(ByVal rec As String, ByVal late As Boolean) As String
    Dim v() As String, w() As String, s As String, i As Long
    v = Split(rec, ChrW(&HE001&))
    s = v(0) & "."
    If v(1) = "-1" Then
        s = s & " Исправление отменено."
    Else
        s = s & Names(v, "-=", "Удалён источник", "Удалены источники") & Names(v, "+", "Добавлен источник", "Добавлены источники")
        If late Then
            s = s & " Номера ещё не исправлены."
        Else
            If v(1) <> "0" Then s = s & " Исправлено ссылок: " & v(1) & "."
            If v(2) <> "0" Then s = s & " Исправлено номеров в списке: " & v(2) & "."
            For i = 3 To UBound(v)
                If Left$(v(i), 1) = "?" Then
                    w = Split(Mid$(v(i), 2), ChrW(&HE002&))
                    s = s & vbCr & "    " & w(0) & ": «" & w(1) & "»"
                End If
            Next
        End If
    End If
    Entry = s & vbCr
End Function

' hist – записи из документа, late – изменения, которые ещё не исправлены
Public Function StoryText(ByVal title As String, ByVal hist As String, ByVal late As String) As String
    Dim a() As String, i As Long, s As String, n As Long, t As String, k As Long
    NG0 = 0: NN = 0
    ReDim KN(0 To NE)
    For i = 1 To NE
        KN(i) = KeyOf(En(i).Text)
    Next
    a = Split(hist, ChrW(&HE000&))
    For i = 0 To UBound(a)
        Collect a(i)
    Next
    If late <> "" Then Collect late
    For i = 1 To NG0
        If GoneT(i) <> "" Then
            k = Times(GoneT(i))
            If k = 0 Or (k = 1 And GoneK(i)) Then
                n = n + 1
                s = s & GoneN(i) & ". " & GoneT(i) & " (" & GoneD(i)
                If GoneK(i) Then s = s & ", повтор"
                s = s & ")" & vbCr
            End If
        End If
    Next
    If n = 0 Then s = "Нет." & vbCr
    t = title & vbCr & "Удалённые источники" & vbCr & s & "Добавленные источники" & vbCr
    s = "": n = 0
    For i = 1 To NN
        If NewT(i) <> "" Then
            If NowAt(NewT(i)) > 0 Then n = n + 1: s = s & NowAt(NewT(i)) & ". " & NewT(i) & " (" & NewD(i) & ")" & vbCr
        End If
    Next
    If n = 0 Then s = "Нет." & vbCr
    t = t & s & "Исправления" & vbCr
    If late <> "" Then t = t & Entry(late, True)
    For i = UBound(a) To 0 Step -1
        t = t & Entry(a(i), False)
    Next
    StoryText = Left$(t, Len(t) - 1)
End Function

Public Sub ShowStory(ByVal src As Document, ByVal hist As String, ByVal late As String)
    Dim d As Document, p As Paragraph, t As String, k As Long
    t = StoryText("История: " & src.Name, hist, late)
    Set d = Documents.Add
    d.Variables.Add "NomerokOff1", "1"
    d.Content.Text = t
    For Each p In d.Paragraphs
        t = TrimAll(p.Range.Text)
        k = k + 1
        If k = 1 Then
            p.Style = -2
        ElseIf t = "Удалённые источники" Or t = "Добавленные источники" Or t = "Исправления" Then
            p.Style = -3
        End If
    Next
    d.Saved = True
End Sub
