Option Explicit

Public Sub DrawGantt()
    On Error GoTo EH

    Dim ws As Worksheet, wsL As Worksheet, wsP As Worksheet
    Set ws = ShByName(SH_GANTT)
    Set wsL = ShByName(SH_LINES)
    Set wsP = ShByName(SH_PROC)
    If ws Is Nothing Or wsL Is Nothing Or wsP Is Nothing Then Exit Sub

    Dim d0 As Date, days As Long, stepMin As Long
    d0 = HorizonStart()
    days = HorizonDays()
    stepMin = StepMinutes()
    If days < 1 Then days = 1

    Dim perDay As Long, totalCols As Long
    perDay = 1440 \ stepMin
    totalCols = days * perDay

    Const FIRST_COL As Long = 4
    Const HDR_ROW As Long = 4
    Const SUB_ROW As Long = 5
    Const FIRST_ROW As Long = 7

    Application.ScreenUpdating = False
    Application.EnableEvents = False

    On Error Resume Next
    ws.UsedRange.UnMerge
    On Error GoTo EH
    ws.UsedRange.Clear
    ws.Cells.ClearComments
    ws.Rows(1).RowHeight = 20
    ws.Rows(2).RowHeight = 18

    ws.Columns(1).ColumnWidth = 10
    ws.Columns(2).ColumnWidth = 20
    ws.Columns(3).ColumnWidth = 8
    If stepMin >= 60 Then
        ws.Range(ws.Columns(FIRST_COL), ws.Columns(FIRST_COL + totalCols - 1)).ColumnWidth = 3.2
    Else
        ws.Range(ws.Columns(FIRST_COL), ws.Columns(FIRST_COL + totalCols - 1)).ColumnWidth = 4.6
    End If

    With ws.Cells(1, 4)
        .Value = "Диаграмма Ганта — загрузка линий"
        .Font.Size = 14
        .Font.Bold = True
    End With
    With ws.Cells(2, 4)
        .Value = "Период: " & Format$(d0, "dd.mm.yyyy") & " — " & Format$(d0 + days - 1, "dd.mm.yyyy") & _
                 "   |   шаг: " & IIf(stepMin >= 60, "1 час", "30 минут")
        .Font.Italic = True
        .Font.Color = RGB(100, 100, 100)
    End With
    ws.Cells(3, 1).Value = "Код"
    ws.Cells(3, 2).Value = "Линия"
    ws.Cells(3, 3).Value = "Часов"
    ws.Range(ws.Cells(3, 1), ws.Cells(3, 3)).Font.Bold = True

    Dim shifts() As ShiftRec, nSh As Long
    ReadShifts ShByName(SH_SHIFT), shifts, nSh

    Dim hol As Object
    Set hol = LoadHolidays()

    ' ---------- линии ----------
    Dim lineLast As Long, lr As Long, nL As Long
    lineLast = LastRowOf(wsL, 1)
    Dim lc() As String, ln() As String, lcol() As Long
    ReDim lc(1 To 1)
    ReDim ln(1 To 1)
    ReDim lcol(1 To 1)
    nL = 0
    For lr = 4 To lineLast
        If HasVal(wsL.Cells(lr, 1).Value) Then
            If NormCode(CStr(wsL.Cells(lr, 8).Value)) <> "НЕТ" Then
                nL = nL + 1
                ReDim Preserve lc(1 To nL)
                ReDim Preserve ln(1 To nL)
                ReDim Preserve lcol(1 To nL)
                lc(nL) = NormCode(CStr(wsL.Cells(lr, 1).Value))
                ln(nL) = CStr(wsL.Cells(lr, 2).Value)
                lcol(nL) = SampleColor(wsL.Cells(lr, 7), RGB(91, 155, 213))
            End If
        End If
    Next lr

    ' ---------- заголовки дней ----------
    Dim wd As Variant
    wd = Split("вс,пн,вт,ср,чт,пт,сб", ",")
    Dim d As Long, c1 As Long, c2 As Long
    For d = 0 To days - 1
        c1 = FIRST_COL + d * perDay
        c2 = c1 + perDay - 1
        With ws.Range(ws.Cells(HDR_ROW, c1), ws.Cells(HDR_ROW, c2))
            .Merge
            .Value = Format$(d0 + d, "dd.mm") & " " & wd(Weekday(d0 + d, vbSunday) - 1)
            .HorizontalAlignment = xlCenter
            .Font.Bold = True
            .Font.Size = 9
            If IsDayOff(d0 + d, hol) Then
                .Interior.Color = OffDayColor()
                .Font.Color = RGB(131, 60, 11)
            Else
                .Interior.Color = RGB(230, 230, 230)
                .Font.Color = RGB(0, 0, 0)
            End If
            .Borders.LineStyle = xlContinuous
            .Borders.Color = RGB(150, 150, 150)
        End With
    Next d

    ' ---------- часы ----------
    Dim hdr() As Variant
    ReDim hdr(1 To 1, 1 To totalCols)
    Dim slot As Long, absMin As Long, hh As Long, mm As Long
    For slot = 0 To totalCols - 1
        absMin = slot * stepMin
        hh = (absMin \ 60) Mod 24
        mm = absMin Mod 60
        If stepMin >= 60 Then
            hdr(1, slot + 1) = Format$(hh, "00")
        Else
            hdr(1, slot + 1) = Format$(hh, "00") & ":" & Format$(mm, "00")
        End If
    Next slot
    With ws.Range(ws.Cells(SUB_ROW, FIRST_COL), ws.Cells(SUB_ROW, FIRST_COL + totalCols - 1))
        .NumberFormat = "@"
        .Value = hdr
        .HorizontalAlignment = xlCenter
        .Font.Size = 8
    End With

    ' ---------- фон смен ----------
    Dim colr() As Long
    ReDim colr(1 To totalCols)
    Dim dt As Date, sc As String, sd As Date, si As Long
    Dim isNight As Boolean, shiftColor As Long, people As Double
    Dim avail As Object
    Set avail = BuildAvailability(d0, days, shifts, nSh)
    For slot = 1 To totalCols
        dt = CDate(CDbl(d0) + (slot - 1) * stepMin / 1440#)
        colr(slot) = RGB(255, 255, 255)
        shiftColor = RGB(255, 255, 255)
        isNight = False
        people = 0
        sc = ""
        sd = 0
        If nSh > 0 Then
            If GetShiftFor(dt, shifts, nSh, sc, sd) Then
                For si = 1 To nSh
                    If shifts(si).Code = sc Then
                        shiftColor = shifts(si).Color
                        isNight = (shifts(si).StartMin >= 720)
                        Exit For
                    End If
                Next si
                If Len(sc) > 0 Then people = AsDbl(avail(DateKey(sd) & "|" & sc))
            End If
        End If
        If IsDayOff(dt, hol) And people <= 0 Then
            If isNight Then
                colr(slot) = OffDayNightColor()
            Else
                colr(slot) = OffDayColor()
            End If
        Else
            colr(slot) = shiftColor
        End If
    Next slot

    Dim lastRow As Long
    lastRow = FIRST_ROW + nL - 1
    If nL > 0 Then
        Dim runStart As Long, runColor As Long
        runStart = 1
        runColor = colr(1)
        For slot = 2 To totalCols + 1
            If slot > totalCols Then
                If runColor <> RGB(255, 255, 255) Then
                    ws.Range(ws.Cells(FIRST_ROW, FIRST_COL + runStart - 1), _
                             ws.Cells(lastRow, FIRST_COL + totalCols - 1)).Interior.Color = runColor
                End If
            ElseIf colr(slot) <> runColor Then
                If runColor <> RGB(255, 255, 255) Then
                    ws.Range(ws.Cells(FIRST_ROW, FIRST_COL + runStart - 1), _
                             ws.Cells(lastRow, FIRST_COL + slot - 2)).Interior.Color = runColor
                End If
                runStart = slot
                runColor = colr(slot)
            End If
        Next slot
    End If

    ' ---------- сетка ----------
    With ws.Range(ws.Cells(SUB_ROW, FIRST_COL), ws.Cells(FIRST_ROW + nL, FIRST_COL + totalCols - 1))
        .Borders.LineStyle = xlContinuous
        .Borders.Color = RGB(210, 210, 210)
        .Borders.Weight = xlHairline
        .Font.Size = 8
        .HorizontalAlignment = xlCenter
    End With

    For d = 0 To days
        c1 = FIRST_COL + d * perDay
        If c1 <= FIRST_COL + totalCols Then
            With ws.Range(ws.Cells(SUB_ROW, c1), ws.Cells(FIRST_ROW + nL, c1))
                .Borders(xlLeft).LineStyle = xlContinuous
                .Borders(xlLeft).Color = RGB(90, 90, 90)
                .Borders(xlLeft).Weight = xlMedium
            End With
        End If
    Next d

    ' ---------- подписи линий ----------
    Dim i As Long, rowIdx As Long
    For i = 1 To nL
        rowIdx = FIRST_ROW + i - 1
        ws.Cells(rowIdx, 1).Value = lc(i)
        ws.Cells(rowIdx, 2).Value = ln(i)
        ws.Cells(rowIdx, 1).Font.Bold = True
        ws.Cells(rowIdx, 1).Interior.Color = lcol(i)
        ws.Cells(rowIdx, 1).Font.Color = TextColorFor(lcol(i))
        ws.Cells(rowIdx, 1).HorizontalAlignment = xlCenter
        ws.Rows(rowIdx).RowHeight = 22
    Next i

    ' ---------- полосы процессов ----------
    Dim hours() As Double
    ReDim hours(1 To WorksheetFunction.Max(1, nL))
    Dim pLast As Long, pr As Long, idx As Long
    Dim st As Date, dm As Double, aMin As Double, bMin As Double
    Dim ca As Long, cb As Long, barColor As Long, txt As String, pIdx As Long
    Dim barRng As Range, prc As ProdRec, txtCell As Range, c As Range
    pLast = LastRowOf(wsP, 1)
    If LastRowOf(wsP, 4) > pLast Then pLast = LastRowOf(wsP, 4)
    For pr = 4 To pLast
        If HasVal(wsP.Cells(pr, 4).Value) And HasVal(wsP.Cells(pr, 5).Value) Then
            If IsDate(wsP.Cells(pr, 8).Value) And IsNumeric(wsP.Cells(pr, 14).Value) Then
                If AsDbl(wsP.Cells(pr, 14).Value) > 0 Then
                    idx = 0
                    For i = 1 To nL
                        If lc(i) = NormCode(CStr(wsP.Cells(pr, 4).Value)) Then
                            idx = i
                            Exit For
                        End If
                    Next i
                    If idx > 0 Then
                        st = CDate(wsP.Cells(pr, 8).Value)
                        dm = AsDbl(wsP.Cells(pr, 14).Value) * 60#
                        aMin = (CDbl(st) - CDbl(d0)) * 1440#
                        bMin = aMin + dm
                        If bMin > 0.5 And aMin < totalCols * stepMin Then
                            ca = Int(aMin / stepMin + 0.0001) + 1
                            cb = Int((bMin - 0.0001) / stepMin) + 1
                            If ca < 1 Then ca = 1
                            If cb > totalCols Then cb = totalCols
                            If ca <= cb Then
                                rowIdx = FIRST_ROW + idx - 1
                                barColor = lcol(idx)
                                pIdx = ProcColorIndex(pr)
                                If pIdx > 0 Then
                                    barColor = PaletteColor(pIdx)
                                ElseIf wsP.Cells(pr, 12).Interior.Pattern <> xlNone Then
                                    barColor = wsP.Cells(pr, 12).Interior.Color
                                End If
                                Set barRng = ws.Range(ws.Cells(rowIdx, FIRST_COL + ca - 1), _
                                                      ws.Cells(rowIdx, FIRST_COL + cb - 1))
                                With barRng
                                    .Interior.Color = barColor
                                    .Borders(xlTop).Color = RGB(50, 50, 50)
                                    .Borders(xlBottom).Color = RGB(50, 50, 50)
                                    .Borders(xlLeft).Color = RGB(50, 50, 50)
                                    .Borders(xlRight).Color = RGB(50, 50, 50)
                                End With
                                ' На полосе: ID процесса — код продукта (кол-во ед.)
                                txt = Trim$(CStr(wsP.Cells(pr, 1).Value))
                                If Len(txt) = 0 Then txt = Trim$(CStr(wsP.Cells(pr, 2).Value))
                                If Len(Trim$(CStr(wsP.Cells(pr, 5).Value))) > 0 Then
                                    txt = txt & " — " & Trim$(CStr(wsP.Cells(pr, 5).Value))
                                End If
                                If Abs(AsDbl(wsP.Cells(pr, 6).Value) - Int(AsDbl(wsP.Cells(pr, 6).Value))) < 0.0001 Then
                                    txt = txt & " (" & Format$(AsDbl(wsP.Cells(pr, 6).Value), "#,##0")
                                Else
                                    txt = txt & " (" & Format$(AsDbl(wsP.Cells(pr, 6).Value), "#,##0.0#")
                                End If
                                If Len(Trim$(CStr(wsP.Cells(pr, 7).Value))) > 0 Then
                                    txt = txt & " " & Trim$(CStr(wsP.Cells(pr, 7).Value))
                                End If
                                txt = txt & ")"
                                If Not RangeHasMerged(barRng) Then
                                    Application.DisplayAlerts = False
                                    On Error Resume Next
                                    barRng.Merge
                                    On Error GoTo EH
                                    Application.DisplayAlerts = True
                                    Set txtCell = ws.Cells(rowIdx, FIRST_COL + ca - 1)
                                Else
                                    Set txtCell = Nothing
                                    For Each c In barRng.Cells
                                        If Not c.MergeCells Then
                                            Set txtCell = c
                                            Exit For
                                        End If
                                    Next c
                                End If
                                If Not txtCell Is Nothing Then
                                    With txtCell
                                        .Value = txt
                                        .Font.Size = 8
                                        .Font.Bold = True
                                        .Font.Color = RGB(0, 0, 0)
                                        .HorizontalAlignment = xlCenter
                                        .ShrinkToFit = True
                                    End With
                                    ' всплывающая заметка с тем же текстом
                                    On Error Resume Next
                                    txtCell.Comment.Delete
                                    txtCell.AddComment txt
                                    On Error GoTo EH
                                End If
                                hours(idx) = hours(idx) + dm / 60#
                            End If
                        End If
                    End If
                End If
            End If
        End If
    Next pr

    For i = 1 To nL
        ws.Cells(FIRST_ROW + i - 1, 3).Value = Round(hours(i), 1)
        ws.Cells(FIRST_ROW + i - 1, 3).NumberFormat = "0.0"
        ws.Cells(FIRST_ROW + i - 1, 3).HorizontalAlignment = xlCenter
    Next i

    ' ---------- легенда ----------
    Dim lgRow As Long
    lgRow = FIRST_ROW + nL + 2
    ws.Cells(lgRow, 1).Value = "Линии"
    ws.Cells(lgRow, 1).Font.Bold = True
    For i = 1 To nL
        lgRow = lgRow + 1
        ws.Cells(lgRow, 1).Interior.Color = lcol(i)
        ws.Cells(lgRow, 2).Value = ln(i)
    Next i

    lgRow = lgRow + 2
    ws.Cells(lgRow, 1).Value = "Смены"
    ws.Cells(lgRow, 1).Font.Bold = True
    For si = 1 To nSh
        lgRow = lgRow + 1
        ws.Cells(lgRow, 1).Interior.Color = shifts(si).Color
        ws.Cells(lgRow, 2).Value = shifts(si).Name & " (" & FormatMin(shifts(si).StartMin) & "–" & FormatMin(shifts(si).EndMin) & ")"
    Next si

    lgRow = lgRow + 2
    ws.Cells(lgRow, 1).Value = "Выходные и праздники"
    ws.Cells(lgRow, 1).Font.Bold = True
    lgRow = lgRow + 1
    ws.Cells(lgRow, 1).Interior.Color = OffDayColor()
    ws.Cells(lgRow, 2).Value = "Сб, Вс, праздники (день)"
    lgRow = lgRow + 1
    ws.Cells(lgRow, 1).Interior.Color = OffDayNightColor()
    ws.Cells(lgRow, 2).Value = "Сб, Вс, праздники (ночь)"

    ' ---------- закрепление ----------
    On Error Resume Next
    Dim prev As Worksheet
    Set prev = ActiveSheet
    ws.Activate
    ActiveWindow.FreezePanes = False
    ws.Range("D7").Select
    ActiveWindow.FreezePanes = True
    PlaceGanttButtons
    ScrollGanttToToday
    prev.Activate
    On Error GoTo EH

    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Exit Sub

EH:
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    MsgBox "Ошибка отрисовки: " & Err.Description, vbCritical, "Планировщик"
End Sub

' Кнопки «Сегодня» и «К процессам» держим в закреплённой зоне столбцов A–C
Private Sub PlaceGanttButtons()
    Dim ws As Worksheet, i As Long, cap As String
    Set ws = ShByName(SH_GANTT)
    If ws Is Nothing Then Exit Sub
    On Error Resume Next
    For i = 1 To ws.Buttons.Count
        cap = Trim$(CStr(ws.Buttons(i).Caption))
        Select Case cap
            Case "Сегодня"
                With ws.Buttons(i)
                    .Left = 2
                    .Top = 1.5
                    .Width = 62
                    .Height = 15
                    .Font.Size = 9
                End With
            Case "К процессам"
                With ws.Buttons(i)
                    .Left = 70
                    .Top = 1.5
                    .Width = 98
                    .Height = 15
                    .Font.Size = 9
                End With
        End Select
    Next i
    On Error GoTo 0
End Sub

Private Function RangeHasMerged(ByVal rng As Range) As Boolean
    Dim c As Range
    If rng Is Nothing Then Exit Function
    For Each c In rng.Cells
        If c.MergeCells Then
            RangeHasMerged = True
            Exit Function
        End If
    Next c
End Function

' Прокрутка шкалы так, чтобы сегодняшний день был у левого края
Public Sub ScrollGanttToToday()
    On Error GoTo EH
    Dim ws As Worksheet, d0 As Date, days As Long, stepMin As Long, perDay As Long
    Dim col As Long, todayCol As Long
    Set ws = ShByName(SH_GANTT)
    If ws Is Nothing Then Exit Sub
    d0 = HorizonStart()
    days = HorizonDays()
    stepMin = StepMinutes()
    If days < 1 Or stepMin < 1 Then Exit Sub
    perDay = 1440 \ stepMin
    col = CLng((CDbl(Date) - CDbl(d0)) * perDay) + 4
    todayCol = col
    If todayCol < 4 Then todayCol = 4
    If todayCol > 4 + days * perDay - 1 Then todayCol = 4
    ws.Activate
    If ActiveWindow.FreezePanes Then
        ActiveWindow.FreezePanes = False
        ws.Range("D7").Select
        ActiveWindow.FreezePanes = True
    End If
    Application.Goto ws.Cells(7, todayCol), True
    Exit Sub
EH:
End Sub

Public Sub GoToday()
    On Error Resume Next
    ScrollGanttToToday
    On Error GoTo 0
End Sub
