Option Explicit

' Ручное изменение кода в «Графике» — сразу перекрашиваем только затронутые ячейки
' (в выходной/праздник фон выходного, в будний день для В/Б/О/С — серый)
Private Sub Worksheet_Change(ByVal Target As Range)
    On Error GoTo EH
    If Target Is Nothing Then Exit Sub
    If Target.Cells.CountLarge > 400 Then Exit Sub

    Dim c As Range, code As String, colr As Long
    Dim shifts() As ShiftRec, nSh As Long, i As Long
    Dim hol As Object, dt As Date
    Dim touched As Boolean
    For Each c In Target.Cells
        If c.Row >= 4 And (c.Column = ROSTER_SHIFT_COL Or c.Column >= ROSTER_FIRST_DAY) Then touched = True
    Next c
    If Not touched Then Exit Sub

    ReadShifts ShByName(SH_SHIFT), shifts, nSh
    Set hol = HolidaysCache()

    Application.EnableEvents = False
    For Each c In Target.Cells
        If c.Row >= 4 And c.Column >= ROSTER_FIRST_DAY Then
            code = ShiftCodeFromCell(c.Value)
            colr = -1
            For i = 1 To nSh
                If shifts(i).code = code Then
                    colr = shifts(i).Color
                    Exit For
                End If
            Next i
            If colr >= 0 Then
                c.Interior.Color = colr
            Else
                dt = 0
                If IsDate(Cells(3, c.Column).Value) Then dt = CDate(Cells(3, c.Column).Value)
                If dt > 0 And IsDayOff(dt, hol) Then
                    c.Interior.Color = OffDayColor()
                ElseIf Len(code) > 0 Then
                    c.Interior.Color = RGB(242, 242, 242)
                Else
                    c.Interior.Pattern = xlNone
                End If
            End If
        ElseIf c.Row >= 4 And c.Column = ROSTER_SHIFT_COL Then
            ' сменили номер смены — красим по цвету бригады
            PaintTeamCell c, CStr(c.Value)
        End If
    Next c
    Application.EnableEvents = True
    Exit Sub
EH:
    ' Не включаем события повторно при вложенных ошибках: их может перехватывать
    ' внешний код, у которого события намеренно выключены.
    If Err.Number <> 0 Then
        If MsgBox("Не удалось перекрасить график: " & Err.Description & vbCrLf & _
                  "Включить обработку событий заново?", vbQuestion + vbYesNo, "График") = vbYes Then
            Application.EnableEvents = True
        End If
    End If
End Sub

' Двойной щелчок по «№ смены» — выбор из списка смен
Private Sub Worksheet_BeforeDoubleClick(ByVal Target As Range, Cancel As Boolean)
    On Error Resume Next
    If Target.Cells.CountLarge <> 1 Then Exit Sub
    If Target.Row < 4 Then Exit Sub
    If Target.Column = ROSTER_SHIFT_COL Then
        Target.Select
        SendKeys "%{DOWN}", False
    End If
    On Error GoTo 0
End Sub

' При открытии рабочего графика показываем первый день текущего месяца.
Private Sub Worksheet_Activate()
    On Error Resume Next
    ScrollRosterToCurrentMonth
    On Error GoTo 0
End Sub
