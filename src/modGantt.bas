Option Explicit

Public Sub DrawGantt()
    On Error GoTo EH

    Dim ws As Worksheet, wsL As Worksheet, wsP As Worksheet
    Set ws = ShByName(SH_GANTT)
    Set wsL = ShByName(SH_LINES)
    Set wsP = ShByName(SH_PROC)
    If ws Is Nothing Or wsL Is Nothing Or wsP Is Nothing Then Exit Sub

    Dim d0 As Date, days As Long, g0 As Date, gDays As Long, gEnd As Date
    Dim stepMin As Long
    d0 = HorizonStart()
    days = HorizonDays()
    stepMin = StepMinutes()
    If days < 1 Then days = 1
    If stepMin < 1 Then stepMin = 30
    g0 = DateSerial(Year(d0), Month(d0) - 1, 1)
    gEnd = DateSerial(Year(d0), Month(d0) + 3, 1)
    gDays = DateDiff("d", g0, gEnd)

    Dim perDay As Long, totalCols As Long
    perDay = 1440 \ stepMin
    totalCols = gDays * perDay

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
        ws.Range(ws.Columns(FIRST_COL), ws.Columns(FIRST_COL + totalCols - 1)).ColumnWidth = 1.6
    End If

    With ws.Cells(1, 4)
        .Value = "Диаграмма Ганта — загрузка линий"
        .Font.Size = 14
        .Font.Bold = True
    End With
    With ws.Cells(2, 4)
        .Value = "Период: " & Format$(g0, "dd.mm.yyyy") & " — " & Format$(gEnd - 1, "dd.mm.yyyy") & _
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
    For d = 0 To gDays - 1
        c1 = FIRST_COL + d * perDay
        c2 = c1 + perDay - 1
        With ws.Range(ws.Cells(HDR_ROW, c1), ws.Cells(HDR_ROW, c2))
            .Merge
            .Value = Format$(g0 + d, "dd.mm.yyyy") & " " & wd(Weekday(g0 + d, vbSunday) - 1)
            .HorizontalAlignment = xlCenter
            .Font.Bold = True
            .Font.Size = 9
            If IsDayOff(g0 + d, hol) Then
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
    ' Раньше подписи часов ставились попарно: на каждую пару получасовых клеток
    ' шло объединение и выравнивание — почти 6000 обращений к листу (около 7 секунд).
    ' Теперь массив подписей пишется за один раз, а выравнивание ставится одной строкой.
    Dim hdr() As Variant
    ReDim hdr(1 To 1, 1 To totalCols)
    Dim slot As Long, absMin As Long, hh As Long, mm As Long
    Dim perHour As Long
    perHour = 60 \ stepMin
    If perHour < 1 Then perHour = 1
    For slot = 0 To totalCols - 1
        If (slot Mod perHour) = 0 Then
            hdr(1, slot + 1) = Format$(((slot Mod perDay) * stepMin) \ 60, "00")
        Else
            hdr(1, slot + 1) = ""
        End If
    Next slot
    With ws.Range(ws.Cells(SUB_ROW, FIRST_COL), ws.Cells(SUB_ROW, FIRST_COL + totalCols - 1))
        .NumberFormat = "@"
        .Value = hdr
        .HorizontalAlignment = xlCenterAcrossSelection
        .Font.Size = 8
    End With

    ' ---------- фон смен ----------
    Dim colr() As Long
    ReDim colr(1 To totalCols)
    Dim avail As Object
    Set avail = BuildAvailability(d0, days, shifts, nSh)

    ' Раньше цвет считался заново для каждого получасового слота (почти 6000 раз).
    ' Смена и её цвет внутри дня не меняются, поэтому считаем один раз на день
    ' и смену, а в цикле по слотам только выбираем готовое.
    Dim dayOff() As Boolean
    Dim shCol() As Long, shNight() As Boolean, shPeople() As Double
Dim shCount As Long, dd As Long, sj As Long, shiftDay As Long, j As Long, si As Long
    Dim dayStart As Date, avKey As String
    shCount = nSh
    If shCount < 1 Then shCount = 1
    ReDim dayOff(0 To gDays - 1)
    ReDim shCol(0 To gDays - 1, 1 To shCount)
    ReDim shNight(0 To gDays - 1, 1 To shCount)
    ReDim shPeople(0 To gDays - 1, 1 To shCount)
    For dd = 0 To gDays - 1
        dayStart = g0 + dd
        dayOff(dd) = IsDayOff(dayStart, hol)
        avKey = DateKey(dayStart)
        For sj = 1 To nSh
            shCol(dd, sj) = shifts(sj).Color
            shNight(dd, sj) = (shifts(sj).StartMin >= 720)
            shPeople(dd, sj) = AsDbl(avail(avKey & "|" & shifts(sj).code))
        Next sj
    Next dd

    Dim slotDay As Long, slotMin As Long, People As Double
    Dim isNight As Boolean, shiftColor As Long
    For slot = 1 To totalCols
        colr(slot) = RGB(255, 255, 255)
        slotDay = (slot - 1) \ perDay
        slotMin = ((slot - 1) Mod perDay) * stepMin
        sj = 0
        shiftDay = slotDay
        For j = 1 To nSh
            If shifts(j).Active Then
                If shifts(j).StartMin < shifts(j).EndMin Then
                    If slotMin >= shifts(j).StartMin And slotMin < shifts(j).EndMin Then
                        sj = j
                        Exit For
                    End If
                Else
                    If slotMin >= shifts(j).StartMin Then
                        sj = j
                        Exit For
                    ElseIf slotMin < shifts(j).EndMin Then
                        sj = j
                        shiftDay = slotDay - 1
                        Exit For
                    End If
                End If
            End If
        Next j

        People = 0
        shiftColor = RGB(255, 255, 255)
        isNight = False
        If sj > 0 Then
            shiftColor = shCol(slotDay, sj)
            isNight = shNight(slotDay, sj)
            If shiftDay >= 0 Then
                If shiftDay <= gDays - 1 Then People = shPeople(shiftDay, sj)
            End If
        End If

        If dayOff(slotDay) And People <= 0 Then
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
    If stepMin = 30 Then
        ws.Range(ws.Cells(SUB_ROW, FIRST_COL), ws.Cells(SUB_ROW, FIRST_COL + totalCols - 1)).HorizontalAlignment = xlCenterAcrossSelection
    End If

    Dim dayRng As Range, dayPart As Range
    Set dayRng = Nothing
    For d = 0 To gDays
        c1 = FIRST_COL + d * perDay
        If c1 <= FIRST_COL + totalCols Then
            Set dayPart = ws.Range(ws.Cells(SUB_ROW, c1), ws.Cells(FIRST_ROW + nL, c1))
            If dayRng Is Nothing Then
                Set dayRng = dayPart
            Else
                Set dayRng = Union(dayRng, dayPart)
            End If
        End If
    Next d
    ' Все границы дней ставим одним обращением: по одному на день было медленно.
    If Not dayRng Is Nothing Then
        With dayRng.Borders(xlLeft)
            .LineStyle = xlContinuous
            .Color = RGB(90, 90, 90)
            .Weight = xlMedium
        End With
    End If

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

    ' ---------- процессы и переналадки по получасовым слотам ----------
    Dim occCount() As Long, ownerRow() As Long, ownerKind() As String, conflictText() As String
    Dim maxLine As Long, pLast As Long, pr As Long, idx As Long
    Dim opStart As Date, prodStart As Date, prodEnd As Date, opEnd As Date
    Dim prodMin As Double, beforeMin As Double, afterMin As Double
    Dim labelText As String, tagText As String, barColor As Long, pIdx As Long
    Dim segStart As Long, segEnd As Long, owner As Long, kind As String, details As String
    Dim visibleStart As Date, visibleEnd As Date, hours() As Double
    Dim repairMin As Long, repStart As Date, repEnd As Date

    maxLine = WorksheetFunction.Max(1, nL)
    ReDim hours(1 To maxLine)
    ReDim occCount(1 To maxLine, 1 To totalCols)
    ReDim ownerRow(1 To maxLine, 1 To totalCols)
    ReDim ownerKind(1 To maxLine, 1 To totalCols)
    ReDim conflictText(1 To maxLine, 1 To totalCols)
    pLast = LastRowOf(wsP, 1)
    If LastRowOf(wsP, 4) > pLast Then pLast = LastRowOf(wsP, 4)
    visibleStart = g0
    visibleEnd = gEnd

    For pr = 4 To pLast
        If HasVal(wsP.Cells(pr, 4).Value) And _
           (HasVal(wsP.Cells(pr, 5).Value) Or IsRepairRow(wsP, pr)) Then
            If IsRepairRow(wsP, pr) Then
                ' ремонт: линия занята на H .. H+V, людей не расходует
                If IsDate(wsP.Cells(pr, 8).Value) Then
                    idx = 0
                    For i = 1 To nL
                        If lc(i) = NormCode(CStr(wsP.Cells(pr, 4).Value)) Then idx = i: Exit For
                    Next i
                    If idx > 0 Then
                        repairMin = CLng(RoundUpTo(AsDbl(wsP.Cells(pr, 22).Value), stepMin))
                        If repairMin > 0 Then
                            repStart = CDate(wsP.Cells(pr, 8).Value)
                            repEnd = CDate(CDbl(repStart) + repairMin / 1440#)
                            tagText = GanttProcTag(wsP, pr)
                            AddGanttOccupancy occCount, ownerRow, ownerKind, conflictText, _
                                idx, repStart, repEnd, g0, stepMin, totalCols, pr, "R", tagText
                        End If
                    End If
                End If
            ElseIf IsDate(wsP.Cells(pr, 8).Value) And IsNumeric(wsP.Cells(pr, 14).Value) Then
                prodMin = AsDbl(wsP.Cells(pr, 14).Value) * 60#
                If prodMin > 0 Then
                    idx = 0
                    For i = 1 To nL
                        If lc(i) = NormCode(CStr(wsP.Cells(pr, 4).Value)) Then idx = i: Exit For
                    Next i
                    If idx > 0 Then
                        opStart = CDate(wsP.Cells(pr, 8).Value)
                        beforeMin = AsDbl(wsP.Cells(pr, 18).Value)
                        afterMin = AsDbl(wsP.Cells(pr, 19).Value)
                        prodStart = CDate(CDbl(opStart) + beforeMin / 1440#)
                        prodEnd = CDate(CDbl(prodStart) + prodMin / 1440#)
                        opEnd = CDate(CDbl(prodEnd) + afterMin / 1440#)
                        tagText = GanttProcTag(wsP, pr)
                        If beforeMin > 0 Then AddGanttOccupancy occCount, ownerRow, ownerKind, conflictText, _
                            idx, opStart, prodStart, g0, stepMin, totalCols, pr, "B", tagText
                        AddGanttOccupancy occCount, ownerRow, ownerKind, conflictText, _
                            idx, prodStart, prodEnd, g0, stepMin, totalCols, pr, "P", tagText
                        If afterMin > 0 Then AddGanttOccupancy occCount, ownerRow, ownerKind, conflictText, _
                            idx, prodEnd, opEnd, g0, stepMin, totalCols, pr, "A", tagText

                        If prodEnd > visibleStart And prodStart < visibleEnd Then
                            hours(idx) = hours(idx) + ((WorksheetFunction.Min(CDbl(prodEnd), CDbl(visibleEnd)) - _
                                WorksheetFunction.Max(CDbl(prodStart), CDbl(visibleStart))) * 24#)
                        End If
                    End If
                End If
            End If
        End If
    Next pr

    For i = 1 To nL
        rowIdx = FIRST_ROW + i - 1
        slot = 1
        Do While slot <= totalCols
            If occCount(i, slot) >= 2 Then
                With ws.Cells(rowIdx, FIRST_COL + slot - 1)
                    .Interior.Pattern = xlPatternLightDown
                    .Interior.Color = RGB(255, 255, 255)
                    .Interior.PatternColor = RGB(220, 0, 0)
                    .Borders.LineStyle = xlContinuous
                    .Borders.Color = RGB(150, 0, 0)
                    .Borders.Weight = xlThin
                    On Error Resume Next
                    .Comment.Delete
                    .AddComment "Пересечение на линии: " & conflictText(i, slot)
                    On Error GoTo EH
                End With
                slot = slot + 1
            ElseIf occCount(i, slot) = 1 Then
                owner = ownerRow(i, slot)
                kind = ownerKind(i, slot)
                segStart = slot
                segEnd = slot
                Do While segEnd < totalCols
                    If occCount(i, segEnd + 1) <> 1 Then Exit Do
                    If ownerRow(i, segEnd + 1) <> owner Or ownerKind(i, segEnd + 1) <> kind Then Exit Do
                    segEnd = segEnd + 1
                Loop
                details = GanttProcessDetails(wsP, owner)
                If kind = "P" Then
                    barColor = lcol(i)
                    pIdx = ProcColorIndex(owner)
                    If pIdx > 0 Then
                        barColor = PaletteColor(pIdx)
                    ElseIf wsP.Cells(owner, 12).Interior.Pattern <> xlNone Then
                        barColor = wsP.Cells(owner, 12).Interior.Color
                    End If
                    labelText = GanttProcessLabel(wsP, owner)
                ElseIf kind = "R" Then
                    barColor = RGB(0, 0, 0)
                    labelText = "Ремонт"
                    details = GanttRepairDetails(wsP, owner)
                Else
                    barColor = RGB(0, 0, 0)
                    If segEnd - segStart + 1 >= 3 Then labelText = "Переналадка" Else labelText = ""
                    details = "Переналадка " & IIf(kind = "B", "до", "после") & vbCrLf & details & _
                              vbCrLf & "Длительность: " & IIf(kind = "B", beforeMin, afterMin) & " мин"
                End If
                PaintGanttSegment ws, rowIdx, FIRST_COL + segStart - 1, FIRST_COL + segEnd - 1, _
                                   barColor, labelText, details, _
                                   (kind = "P" And IsProcessLockedByCompletion(wsP, owner, False)), _
                                   StripeColorFor(kind)
                slot = segEnd + 1
            Else
                slot = slot + 1
            End If
        Loop
    Next i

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
    Dim ws As Worksheet, d0 As Date, g0 As Date, gEnd As Date, gDays As Long
    Dim stepMin As Long, perDay As Long, col As Long, todayCol As Long
    Set ws = ShByName(SH_GANTT)
    If ws Is Nothing Then Exit Sub
    d0 = HorizonStart()
    g0 = DateSerial(Year(d0), Month(d0) - 1, 1)
    gEnd = DateSerial(Year(d0), Month(d0) + 3, 1)
    gDays = DateDiff("d", g0, gEnd)
    stepMin = StepMinutes()
    If gDays < 1 Or stepMin < 1 Then Exit Sub
    perDay = 1440 \ stepMin
    col = CLng((CDbl(Date) + 6# / 24# - CDbl(g0)) * perDay) + 4
    todayCol = col
    If todayCol < 4 Then todayCol = 4
    If todayCol > 4 + gDays * perDay - 1 Then todayCol = 4
    ws.Activate
    If ActiveWindow.FreezePanes Then
        ActiveWindow.FreezePanes = False
        ws.Range("D7").Select
        ActiveWindow.FreezePanes = True
    End If
    Application.GoTo ws.Cells(7, todayCol), True
    Exit Sub
EH:
End Sub

Public Sub GoToday()
    On Error Resume Next
    ScrollGanttToToday
    On Error GoTo 0
End Sub

Private Sub AddGanttOccupancy(ByRef counts() As Long, ByRef owners() As Long, _
        ByRef kinds() As String, ByRef labels() As String, ByVal lineIdx As Long, _
        ByVal startDt As Date, ByVal endDt As Date, ByVal origin As Date, _
        ByVal stepMin As Long, ByVal totalCols As Long, ByVal processRow As Long, _
        ByVal stage As String, ByVal tag As String)
    Dim firstSlot As Long, lastSlot As Long, c As Long
    If endDt <= startDt Then Exit Sub
    firstSlot = Int((CDbl(startDt) - CDbl(origin)) * 1440# / stepMin + 0.0001) + 1
    lastSlot = Int(((CDbl(endDt) - CDbl(origin)) * 1440# - 0.0001) / stepMin) + 1
    If firstSlot < 1 Then firstSlot = 1
    If lastSlot > totalCols Then lastSlot = totalCols
    If firstSlot > lastSlot Then Exit Sub
    For c = firstSlot To lastSlot
        counts(lineIdx, c) = counts(lineIdx, c) + 1
        If counts(lineIdx, c) = 1 Then
            owners(lineIdx, c) = processRow
            kinds(lineIdx, c) = stage
            labels(lineIdx, c) = tag
        ElseIf InStr(1, "|" & labels(lineIdx, c) & "|", "|" & tag & "|", vbTextCompare) = 0 Then
            labels(lineIdx, c) = labels(lineIdx, c) & " / " & tag
        End If
    Next c
End Sub

Private Function GanttProcTag(ByVal ws As Worksheet, ByVal r As Long) As String
    GanttProcTag = Trim$(CStr(ws.Cells(r, 1).Value))
    If Len(GanttProcTag) = 0 Then GanttProcTag = Trim$(CStr(ws.Cells(r, 2).Value))
    If Len(GanttProcTag) = 0 Then GanttProcTag = "стр. " & r
End Function

Private Function GanttProcessLabel(ByVal ws As Worksheet, ByVal r As Long) As String
    Dim s As String, qty As Double
    s = GanttProcTag(ws, r) & " — " & Trim$(CStr(ws.Cells(r, 5).Value))
    qty = AsDbl(ws.Cells(r, 6).Value)
    If Abs(qty - Int(qty)) < 0.0001 Then
        s = s & " (" & Format$(qty, "#,##0")
    Else
        s = s & " (" & Format$(qty, "#,##0.0#")
    End If
    If Len(Trim$(CStr(ws.Cells(r, 7).Value))) > 0 Then s = s & " " & Trim$(CStr(ws.Cells(r, 7).Value))
    GanttProcessLabel = s & ")"
End Function

Private Function GanttProcessDetails(ByVal ws As Worksheet, ByVal r As Long) As String
    Dim prodMin As Double, setupMin As Double
    prodMin = AsDbl(ws.Cells(r, 14).Value) * 60#
    setupMin = AsDbl(ws.Cells(r, 18).Value) + AsDbl(ws.Cells(r, 19).Value)
    GanttProcessDetails = "Процесс " & GanttProcTag(ws, r) & vbCrLf & _
        "Заказ: " & Trim$(CStr(ws.Cells(r, 2).Value)) & vbCrLf & _
        "Продукт: " & Trim$(CStr(ws.Cells(r, 5).Value)) & vbCrLf & _
        "Длит.: " & DurText(prodMin) & " (с наладкой " & DurText(prodMin + setupMin) & ")" & vbCrLf & _
        "Примечание: " & Trim$(CStr(ws.Cells(r, 13).Value)) & vbCrLf & _
        "Наладка до/после: " & AsLng(ws.Cells(r, 18).Value) & "/" & _
        AsLng(ws.Cells(r, 19).Value) & " мин; люди: " & NumText(AsDbl(ws.Cells(r, 20).Value))
End Function

' Длительность в часах и минутах: 155 -> «2 ч 35 мин»
Private Function DurText(ByVal minutes As Double) As String
    Dim m As Long
    m = CLng(RoundUpTo(minutes, 1))
    If m < 0 Then m = 0
    If m < 60 Then
        DurText = CStr(m) & " мин"
    ElseIf m Mod 60 = 0 Then
        DurText = CStr(m \ 60) & " ч"
    Else
        DurText = CStr(m \ 60) & " ч " & Format$(m Mod 60, "00") & " мин"
    End If
End Function

Private Function GanttRepairDetails(ByVal ws As Worksheet, ByVal r As Long) As String
    Dim s As String
    s = "Ремонт " & GanttProcTag(ws, r) & vbCrLf & _
        "Линия: " & Trim$(CStr(ws.Cells(r, 4).Value)) & vbCrLf
    If IsDate(ws.Cells(r, 8).Value) Then
        s = s & "Начало: " & Format$(CDate(ws.Cells(r, 8).Value), "dd.mm.yyyy hh:nn") & vbCrLf
    End If
    s = s & "Длительность: " & AsLng(ws.Cells(r, 22).Value) & " мин" & vbCrLf & _
        "Примечание: " & Trim$(CStr(ws.Cells(r, 13).Value))
    GanttRepairDetails = s
End Function

' Цвет наклонных линий внутри полосы: -1 = без узора.
' Цвет наклонных линий внутри полосы: -1 = без узора.
' Ремонт — жёлтые линии по чёрному, переналадка — оранжевые по чёрному.
Private Function StripeColorFor(ByVal kind As String) As Long
    Select Case kind
    Case "R"
        StripeColorFor = RGB(255, 217, 0)
    Case "B", "A"
        StripeColorFor = RGB(237, 125, 49)
    Case Else
        StripeColorFor = -1
    End Select
End Function

Private Sub PaintGanttSegment(ByVal ws As Worksheet, ByVal rowIdx As Long, _
        ByVal firstCol As Long, ByVal lastCol As Long, ByVal fillColor As Long, _
        ByVal labelText As String, ByVal noteText As String, _
        Optional ByVal completed As Boolean = False, _
        Optional ByVal stripeColor As Long = -1)
    Dim barRng As Range, firstCell As Range, oldAlerts As Boolean
    Set barRng = ws.Range(ws.Cells(rowIdx, firstCol), ws.Cells(rowIdx, lastCol))
    barRng.Interior.Color = fillColor
    If stripeColor >= 0 Then
        With barRng.Interior
            .Pattern = xlPatternDown
            .PatternColor = stripeColor
        End With
    End If
    With barRng.Borders
        .LineStyle = xlContinuous
        .Color = RGB(50, 50, 50)
        .Weight = xlThin
    End With
    Set firstCell = ws.Cells(rowIdx, firstCol)
    If lastCol > firstCol Then
        oldAlerts = Application.DisplayAlerts
        Application.DisplayAlerts = False
        barRng.Merge
        Application.DisplayAlerts = oldAlerts
    End If
    ' завершённый процесс: полоса сохраняет свой цвет, вокруг — жирная серая рамка
    If completed Then
        With barRng.Borders
            .LineStyle = xlContinuous
            .Color = RGB(115, 115, 115)
            .Weight = xlMedium
        End With
        noteText = noteText & vbCrLf & "Статус: завершён"
    End If
    If Len(labelText) > 0 Then
        With firstCell
            .Value = labelText
            .Font.Size = 8
            .Font.Bold = True
            .Font.Color = TextColorFor(fillColor)
            .HorizontalAlignment = xlCenter
            .ShrinkToFit = True
        End With
    End If
    On Error Resume Next
    firstCell.Comment.Delete
    firstCell.AddComment noteText
    With firstCell.Comment.Shape
        .Width = 213
        .Height = 85
        .TextFrame.AutoSize = False
        .TextFrame.Characters.Font.Size = 8
    End With
    On Error GoTo 0
End Sub





