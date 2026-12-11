Option Explicit

Public Function Compute() As Boolean
    On Error GoTo EH
    
    Dim wsP As Worksheet
    Set wsP = ShByName(SH_PROC)
    If wsP Is Nothing Then Exit Function
    
    EnsureSetupColumns wsP
    ResetHolidays
    SyncRoster
    RepaintRoster
    
    Dim d0 As Date, days As Long, stepMin As Long
    d0 = HorizonStart()
    days = HorizonDays()
    stepMin = StepMinutes()
    If days < 1 Then days = 1
    
    Dim shifts() As ShiftRec, nSh As Long
    ReadShifts ShByName(SH_SHIFT), shifts, nSh
    If nSh = 0 Then
        MsgBox "На листе «Смены» нет активных смен.", vbExclamation, "Планировщик"
        Exit Function
    End If
    
    Dim prodArr As Variant, lineArr As Variant
    prodArr = ReadBlock(ShByName(SH_PROD), 4, 20)
    lineArr = ReadBlock(ShByName(SH_LINES), 4, 9)
    
    Dim avail As Object, availP As Object
    Set avail = BuildAvailability(d0, days, shifts, nSh, "Основной")
    Set availP = BuildAvailability(d0, days, shifts, nSh, "Праймер")
    
    Dim last As Long, r As Long, i As Long, j As Long, k As Long
    last = LastRowOf(wsP, 1)
    If LastRowOf(wsP, 4) > last Then last = LastRowOf(wsP, 4)
    If LastRowOf(wsP, 5) > last Then last = LastRowOf(wsP, 5)
    ' Результаты прошлого расчёта могли остаться ниже данных —
    ' их тоже нужно очистить, иначе статус «висит» на пустой строке.
    If LastRowOf(wsP, 14) > last Then last = LastRowOf(wsP, 14)
    If LastRowOf(wsP, 15) > last Then last = LastRowOf(wsP, 15)
    If LastRowOf(wsP, 16) > last Then last = LastRowOf(wsP, 16)
    If LastRowOf(wsP, 17) > last Then last = LastRowOf(wsP, 17)
    If LastRowOf(wsP, 21) > last Then last = LastRowOf(wsP, 21)
    Dim P() As ProcRec
    Dim n As Long
    n = 0
    If last >= 4 Then
        ReDim P(1 To last - 3)
    Else
        ReDim P(1 To 1)
    End If
    
    For r = 4 To last
        If HasVal(wsP.Cells(r, 4).Value) Then
            If HasVal(wsP.Cells(r, 5).Value) Or IsRepairRow(wsP, r) Then
                If Not IsProcessLockedByCompletion(wsP, r) Then
                    If Not HasVal(wsP.Cells(r, 1).Value) Then
                        EnsureProcId r
                    End If
                    If IsRepairRow(wsP, r) Then
                        EnsureRepairColor r
                    Else
                        EnsureProcColor r
                    End If
                    n = n + 1
                    P(n) = ReadProc(wsP, r, prodArr, lineArr, stepMin, d0, days, shifts, nSh, avail, availP)
                End If
            End If
        End If
    Next r
    
    ClearResults wsP, last
    
    If n = 0 Then
        WriteSummary d0, days, shifts, nSh, Nothing, avail, availP
        Compute = True
        Exit Function
    End If
    ReDim Preserve P(1 To n)
    
    ' --- пересечения на одной линии
    For i = 1 To n
        If P(i).status <> "Ошибка" Then
            For j = i + 1 To n
                If P(j).status <> "Ошибка" Then
                    If P(i).lineCode = P(j).lineCode And P(i).shop = P(j).shop Then
                        If P(i).startDt < P(j).endDt And P(j).startDt < P(i).endDt Then
                            SetStatus P(i), "Конфликт процессов"
                            SetStatus P(j), "Конфликт процессов"
                            P(i).Msg = AddMsg(P(i).Msg, "Пересечение с " & _
                                       IIf(P(j).IsRepair, "ремонтом", "процессом") & " ID: " & ProcLabel(P(j)))
                            P(j).Msg = AddMsg(P(j).Msg, "Пересечение с " & _
                                       IIf(P(i).IsRepair, "ремонтом", "процессом") & " ID: " & ProcLabel(P(i)))
                        End If
                    End If
                End If
            Next j
        End If
    Next i
    
    ' --- загрузка людей по сменам
    Dim load As Object
    Set load = CreateObject("Scripting.Dictionary")
    Dim pKeys() As String
    ReDim pKeys(1 To n)
    
    Dim dd As Date, ov As Double, key As String, covered As Double
    Dim ovProd As Double, ovBefore As Double, ovAfter As Double
    For i = 1 To n
        pKeys(i) = "|"
        If P(i).status <> "Ошибка" And Not P(i).IsRepair Then
            covered = 0
            For k = -1 To days
                dd = d0 + k
                For j = 1 To nSh
                    key = DateKey(dd) & "|" & P(i).shop & "|" & shifts(j).code
                    ovProd = ShiftOverlap(P(i).ProdStartDt, P(i).ProdEndDt, dd, shifts(j))
                    ovBefore = ShiftOverlap(P(i).startDt, P(i).ProdStartDt, dd, shifts(j))
                    ovAfter = ShiftOverlap(P(i).ProdEndDt, P(i).endDt, dd, shifts(j))
                    If ovProd > 0.0001 Then
                        covered = covered + ovProd
                        load(key) = AsDbl(load(key)) + P(i).People * ovProd / ShiftLenMin(shifts(j))
                        pKeys(i) = pKeys(i) & key & "|"
                    End If
                    If ovBefore > 0.0001 Then
                        covered = covered + ovBefore
                        load(key) = AsDbl(load(key)) + P(i).setupPeople * ovBefore / ShiftLenMin(shifts(j))
                        pKeys(i) = pKeys(i) & key & "|"
                    End If
                    If ovAfter > 0.0001 Then
                        covered = covered + ovAfter
                        load(key) = AsDbl(load(key)) + P(i).setupPeople * ovAfter / ShiftLenMin(shifts(j))
                        pKeys(i) = pKeys(i) & key & "|"
                    End If
                Next j
            Next k
            If covered < P(i).durMin + P(i).SetupBeforeMin + P(i).SetupAfterMin - 0.5 Then
                If P(i).status <> "Вне горизонта" Then
                    SetStatus P(i), "Вне смены"
                    P(i).Msg = AddMsg(P(i).Msg, "Часть времени вне смен")
                End If
            End If
        End If
    Next i
    
    Dim bad As Object
    Set bad = CreateObject("Scripting.Dictionary")
    Dim v As Variant, needQ As Double, haveQ As Double
    For Each v In load.keys
        needQ = AsDbl(load(v))
        If InStr(1, CStr(v), "|ПРАЙМЕР|", vbTextCompare) > 0 Then
            haveQ = AsDbl(availP(v))
        Else
            haveQ = AsDbl(avail(v))
        End If
        If needQ > haveQ + 0.001 Then
            bad(CStr(v)) = "нужно " & NumText(needQ) & " чел.-смен, есть " & NumText(haveQ)
        End If
    Next v
    
    Dim bv As Variant
    For i = 1 To n
        For Each bv In bad.keys
            If InStr(pKeys(i), "|" & CStr(bv) & "|") > 0 Then
                SetStatus P(i), "Нехватка людей"
                P(i).Msg = AddMsg(P(i).Msg, "Смена " & ShiftKeyText(CStr(bv)) & ": " & bad(bv))
            End If
        Next bv
    Next i
    
    ' --- вывод результатов
    Dim cc As Long
    For i = 1 To n
        r = P(i).Row
        If P(i).durMin > 0 Then
            wsP.Cells(r, 14).Value = P(i).durMin / 60
            wsP.Cells(r, 15).Value = P(i).endDt
        End If
        wsP.Cells(r, 16).Value = P(i).status
        wsP.Cells(r, 17).Value = P(i).Msg
        Select Case P(i).status
        Case "ОК": cc = RGB(226, 239, 218)
        Case "Вне смены": cc = RGB(255, 242, 204)
        Case "Выходные": cc = RGB(248, 203, 173)
        Case "Вне горизонта": cc = RGB(217, 217, 217)
        Case "Нехватка людей": cc = RGB(252, 228, 214)
        Case "Конфликт процессов": cc = RGB(255, 199, 206)
        Case "Ошибка": cc = RGB(200, 80, 80)
        Case Else: cc = RGB(255, 255, 255)
        End Select
        wsP.Cells(r, 16).Interior.Color = cc
        If P(i).status = "Ошибка" Then
            wsP.Cells(r, 16).Font.Color = RGB(255, 255, 255)
        Else
            wsP.Cells(r, 16).Font.Color = RGB(0, 0, 0)
        End If
    Next i
    
    ' высота строк под длинный текст «Сообщение»
    On Error Resume Next
    If last >= 4 Then wsP.Rows("4:" & CStr(last)).EntireRow.AutoFit
    On Error GoTo EH
    
    WriteSummary d0, days, shifts, nSh, load, avail, availP
    Compute = True
    Exit Function
    
EH:
    MsgBox "Ошибка расчёта: " & Err.Description, vbCritical, "Планировщик"
    Compute = False
End Function


' Setup fields are an extension to the existing process columns A:Q.
Public Sub EnsureSetupColumns(ByVal ws As Worksheet)
    Dim last As Long, r As Long
    If ws Is Nothing Then Exit Sub
    If Len(Trim$(CStr(ws.Cells(3, 18).Value))) = 0 Then ws.Cells(3, 18).Value = "Наладка до, мин"
    If Len(Trim$(CStr(ws.Cells(3, 19).Value))) = 0 Then ws.Cells(3, 19).Value = "Наладка после, мин"
    If Len(Trim$(CStr(ws.Cells(3, 20).Value))) = 0 Then ws.Cells(3, 20).Value = "Люди наладки"
    If Len(Trim$(CStr(ws.Cells(3, 23).Value))) = 0 Then ws.Cells(3, 23).Value = "Завершён"
    If Len(Trim$(CStr(ws.Cells(3, 21).Value))) = 0 Then ws.Cells(3, 21).Value = "Тип события"
    If Len(Trim$(CStr(ws.Cells(3, 22).Value))) = 0 Then ws.Cells(3, 22).Value = "Длительность ремонта, мин"
    With ws.Range(ws.Cells(3, 18), ws.Cells(3, 20))
        .Font.Bold = True
        .WrapText = True
        .Interior.Color = RGB(31, 78, 121)
        .Font.Color = RGB(255, 255, 255)
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .Borders.LineStyle = xlContinuous
        .Borders.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(31, 78, 121)
        .Font.Color = RGB(255, 255, 255)
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .Borders.LineStyle = xlContinuous
        .Borders.Color = RGB(255, 255, 255)
    End With
    
    With ws.Cells(3, 23)
        .Font.Bold = True
        .WrapText = True
        .Interior.Color = RGB(31, 78, 121)
        .Font.Color = RGB(255, 255, 255)
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .Borders.LineStyle = xlContinuous
        .Borders.Color = RGB(255, 255, 255)
    End With
    ws.Columns(23).ColumnWidth = 12

    With ws.Range(ws.Cells(3, 21), ws.Cells(3, 22))
        .Font.Bold = True
        .WrapText = True
        .Interior.Color = RGB(31, 78, 121)
        .Font.Color = RGB(255, 255, 255)
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .Borders.LineStyle = xlContinuous
        .Borders.Color = RGB(255, 255, 255)
    End With
    ws.Columns(21).ColumnWidth = 14
    ws.Columns(22).ColumnWidth = 18

    last = LastProcRow(ws)
    If last >= 4 Then
        ws.Range(ws.Cells(4, 23), ws.Cells(last, 23)).NumberFormat = """завершён"";;;"
        ws.Range(ws.Cells(4, 22), ws.Cells(last, 22)).NumberFormat = "0"
        ' Отметка завершения хранится числом 1: формат показывает слово «завершён»
        For r = 4 To last
            If VarType(ws.Cells(r, 23).Value) = vbBoolean Then
                If ws.Cells(r, 23).Value Then
                    ws.Cells(r, 23).Value = 1
                Else
                    ws.Cells(r, 23).ClearContents
                End If
            End If
        Next r
    End If
    
    ws.Columns(18).ColumnWidth = 15
    ws.Columns(19).ColumnWidth = 18
    ws.Columns(20).ColumnWidth = 14
    last = LastProcRow(ws)
    For r = 4 To last
        If AsDbl(ws.Cells(r, 18).Value) = 0 Then ws.Cells(r, 18).ClearContents
        If AsDbl(ws.Cells(r, 19).Value) = 0 Then ws.Cells(r, 19).ClearContents
        If AsDbl(ws.Cells(r, 20).Value) = 0 Then ws.Cells(r, 20).ClearContents
    Next r
    If last >= 4 Then
        ws.Range(ws.Cells(4, 18), ws.Cells(last, 20)).NumberFormat = "0.0#"
        With ws.Range(ws.Cells(4, 18), ws.Cells(last, 20)).Borders
            .LineStyle = xlContinuous
            .Color = RGB(217, 225, 242)
            .Weight = xlHairline
        End With
        ws.Range(ws.Cells(4, 18), ws.Cells(last, 20)).HorizontalAlignment = xlCenter
    End If
End Sub

Private Function ProcLabel(ByRef P As ProcRec) As String
    If Len(P.id) > 0 Then
        ProcLabel = P.id
    Else
        ProcLabel = "стр. " & P.Row
    End If
End Function

Public Sub ClearResults(ByVal ws As Worksheet, ByVal last As Long)
    Dim r As Long
    If last < 4 Then Exit Sub

    For r = 4 To last
        If Not IsProcessLockedByCompletion(ws, r) Then
            ws.Cells(r, 14).ClearContents
            ws.Cells(r, 15).ClearContents
            ws.Cells(r, 16).ClearContents
            ws.Cells(r, 17).ClearContents
            ws.Cells(r, 16).Interior.Pattern = xlNone
            ws.Cells(r, 16).Font.Color = RGB(0, 0, 0)
        End If
    Next r
End Sub

Private Function ShiftKeyText(ByVal key As String) As String
    Dim parts() As String
    parts = Split(key, "|")
    If UBound(parts) < 2 Then
        ShiftKeyText = key
        Exit Function
    End If
    If IsNumeric(parts(0)) Then
        ShiftKeyText = Format$(CDate(CDbl(parts(0))), "dd.mm") & " " & parts(2)
    Else
        ShiftKeyText = key
    End If
End Function

Private Function ReadProc(ByVal ws As Worksheet, ByVal r As Long, ByVal prodArr As Variant, ByVal lineArr As Variant, ByVal stepMin As Long, ByVal d0 As Date, ByVal days As Long, ByRef shifts() As ShiftRec, ByVal nSh As Long, ByVal avail As Object, ByVal availP As Object) As ProcRec
    Dim P As ProcRec
    Dim pi As Long, li As Long
    Dim LREC As LineRec
     Dim hasStart As Boolean
    Dim rawMin As Double, smin As Double

    P = EmptyProc()
    P.Row = r
    P.id = Trim$(CStr(ws.Cells(r, 1).Value))
    P.OrderNo = Trim$(CStr(ws.Cells(r, 2).Value))
    P.Client = Trim$(CStr(ws.Cells(r, 3).Value))
    P.lineCode = NormCode(CStr(ws.Cells(r, 4).Value))
    P.prodCode = NormCode(CStr(ws.Cells(r, 5).Value))
    P.qty = AsDbl(ws.Cells(r, 6).Value)
    P.Unit = Trim$(CStr(ws.Cells(r, 7).Value))
    P.note = Trim$(CStr(ws.Cells(r, 13).Value))

    ' Ремонт линии: линия + начало + длительность, без продукта и людей.
    If IsRepairRow(ws, r) Then
        P.IsRepair = True
        li = FindCode(lineArr, P.lineCode, 1)
        If li = 0 Then
            P.status = "Ошибка"
            P.Msg = "Линия не найдена в справочнике"
            ReadProc = P
            Exit Function
        End If
        P.shop = ShopName(CStr(lineArr(li, 9)))
        P.People = 0
        P.repairMin = CLng(RoundUpTo(AsDbl(ws.Cells(r, 22).Value), stepMin))
        If P.repairMin < stepMin Then
            P.status = "Ошибка"
            P.Msg = "Не задана длительность ремонта"
            ReadProc = P
            Exit Function
        End If
        If IsDate(ws.Cells(r, 8).Value) Then
            P.startDt = CDate(ws.Cells(r, 8).Value)
            hasStart = True
        ElseIf IsNumeric(ws.Cells(r, 8).Value) Then
            P.startDt = CDate(CDbl(ws.Cells(r, 8).Value))
            hasStart = True
        End If
        If Not hasStart Then
            P.status = "Ошибка"
            P.Msg = "Не задано время начала"
            ReadProc = P
            Exit Function
        End If
        smin = (CDbl(P.startDt) - CDbl(d0)) * 1440#
        smin = RoundUpTo(smin, stepMin)
        P.startDt = CDate(CDbl(d0) + smin / 1440#)
        P.durMin = P.repairMin
        P.ProdStartDt = P.startDt
        P.ProdEndDt = CDate(CDbl(P.startDt) + P.durMin / 1440#)
        P.endDt = P.ProdEndDt
        If smin < 0 Then
            SetStatus P, "Вне горизонта"
            P.Msg = AddMsg(P.Msg, "Начало раньше начала горизонта")
        End If
        If smin + P.durMin > days * 1440# + 0.5 Then
            SetStatus P, "Вне горизонта"
            P.Msg = AddMsg(P.Msg, "Конец позже конца горизонта")
        End If
        If P.status = "" Then P.status = "ОК"
        ReadProc = P
        Exit Function
    End If

    pi = FindCode(prodArr, P.prodCode, 1)
    li = FindCode(lineArr, P.lineCode, 1)

    If li = 0 Then
        P.status = "Ошибка"
        P.Msg = "Линия не найдена в справочнике"
        ReadProc = P
        Exit Function
    End If
    If pi = 0 Then
        P.status = "Ошибка"
        P.Msg = "Продукт не найден в справочнике"
        ReadProc = P
        Exit Function
    End If

    P.shop = ShopName(CStr(lineArr(li, 9)))

    If Not LineAllowsType(CStr(lineArr(li, 3)), CStr(prodArr(pi, 5))) Then
        P.status = "Ошибка"
        P.Msg = "Тип линии «" & Trim$(CStr(lineArr(li, 3))) & "» линии " & _
                P.lineCode & " не подходит продукту (тип линии продукта: " & _
                Trim$(CStr(prodArr(pi, 5))) & ")"
        ReadProc = P
        Exit Function
    End If

    P.speed = AsDbl(ws.Cells(r, 10).Value)
    P.streams = AsDbl(ws.Cells(r, 11).Value)
    P.People = AsDbl(ws.Cells(r, 9).Value)
    P.SetupBeforeMin = CLng(RoundUpTo(AsDbl(ws.Cells(r, 18).Value), stepMin))
    P.SetupAfterMin = CLng(RoundUpTo(AsDbl(ws.Cells(r, 19).Value), stepMin))
    P.setupPeople = AsDbl(ws.Cells(r, 20).Value)

    If P.speed <= 0 Then P.speed = AsDbl(prodArr(pi, 17))
    If P.streams <= 0 Then P.streams = AsDbl(prodArr(pi, 14))
    If P.People <= 0 Then P.People = AsDbl(prodArr(pi, 18))
    If P.speed <= 0 Then P.speed = AsDbl(lineArr(li, 4))
    If P.streams <= 0 Then P.streams = AsDbl(lineArr(li, 5))
    If P.People <= 0 Then P.People = AsDbl(lineArr(li, 6))
    If P.People <= 0 Then P.People = 1
    If P.SetupBeforeMin > 0 Or P.SetupAfterMin > 0 Then
        If P.setupPeople <= 0 Then P.setupPeople = AsDbl(prodArr(pi, 18))
        If P.setupPeople <= 0 Then P.setupPeople = AsDbl(lineArr(li, 6))
        If P.setupPeople <= 0 Then P.setupPeople = P.People
    End If

    LREC = GetLine(P.lineCode)
    If ws.Cells(r, 12).Interior.Pattern <> xlNone Then
        P.HasColor = True
        P.Color = ws.Cells(r, 12).Interior.Color
    Else
        P.HasColor = False
        P.Color = LREC.Color
        If P.Color = 0 Then P.Color = RGB(91, 155, 213)
    End If

    If IsDate(ws.Cells(r, 8).Value) Then
        P.startDt = CDate(ws.Cells(r, 8).Value)
        hasStart = True
    ElseIf IsNumeric(ws.Cells(r, 8).Value) Then
        P.startDt = CDate(CDbl(ws.Cells(r, 8).Value))
        hasStart = True
    End If

    If Not hasStart Then
        P.status = "Ошибка"
        P.Msg = "Не задано время начала"
        ReadProc = P
        Exit Function
    End If
    If P.qty <= 0 Then
        P.status = "Ошибка"
        P.Msg = "Не задано количество"
        ReadProc = P
        Exit Function
    End If
    If P.speed <= 0 Then
        P.status = "Ошибка"
        P.Msg = "Не задана скорость"
        ReadProc = P
        Exit Function
    End If
    If P.streams <= 0 Then
        P.status = "Ошибка"
        P.Msg = "Не задано число ручьёв"
        ReadProc = P
        Exit Function
    End If

    rawMin = P.qty / (P.speed * P.streams)
    P.durMin = CLng(RoundUpTo(rawMin, stepMin))
    If P.durMin < stepMin Then P.durMin = stepMin

    smin = (CDbl(P.startDt) - CDbl(d0)) * 1440#
    smin = RoundUpTo(smin, stepMin)
    P.startDt = CDate(CDbl(d0) + smin / 1440#)
    P.ProdStartDt = CDate(CDbl(P.startDt) + P.SetupBeforeMin / 1440#)
    P.ProdEndDt = CDate(CDbl(P.ProdStartDt) + P.durMin / 1440#)
    P.endDt = CDate(CDbl(P.ProdEndDt) + P.SetupAfterMin / 1440#)

    If smin < 0 Then
        SetStatus P, "Вне горизонта"
        P.Msg = AddMsg(P.Msg, "Начало раньше начала горизонта")
    End If
    If smin + P.durMin > days * 1440# + 0.5 Then
        SetStatus P, "Вне горизонта"
        P.Msg = AddMsg(P.Msg, "Конец позже конца горизонта")
    End If

    ' --- работа в выходной, если в «Графике» на это время никого нет
    Dim hol As Object, offD As Date, mins As Double, qtyMax As Double
    Dim slotS As Date, slotJ As Long, slotTxt As String
    Dim availShop As Object
    Set hol = HolidaysCache()
    If P.shop = "Праймер" Then
        Set availShop = availP
    Else
        Set availShop = avail
    End If
    offD = FirstUnstaffed(P.startDt, P.endDt, shifts, nSh, hol, availShop, slotS, slotJ)
    If offD > 0 Then
        SetStatus P, "Выходные"
        slotTxt = "Выходной " & Format$(slotS, "dd.mm") & " (" & shifts(slotJ).Name & " " & _
                  FormatMin(shifts(slotJ).StartMin) & "–" & FormatMin(shifts(slotJ).EndMin) & _
                  "): людей в графике нет"
        P.Msg = AddMsg(P.Msg, slotTxt)
        mins = (CDbl(offD) - CDbl(P.startDt)) * 1440#
        If mins > 0 And stepMin > 0 Then mins = Int(mins / stepMin + 0.0001) * stepMin
        qtyMax = Int(P.speed * P.streams * mins)
        If qtyMax > 0 Then
            P.Msg = AddMsg(P.Msg, "чтобы успеть, укажите не больше " & _
                                  Format$(qtyMax, "#,##0") & _
                                  IIf(Len(P.Unit) > 0, " " & P.Unit, "") & _
                                  " или сдвиньте начало")
        Else
            P.Msg = AddMsg(P.Msg, "начало уже в нерабочее время — сдвиньте начало")
        End If
    End If

    If P.status = "" Then P.status = "ОК"
    ReadProc = P
End Function

Public Function BuildAvailability(ByVal d0 As Date, ByVal days As Long, ByRef shifts() As ShiftRec, ByVal nSh As Long, Optional ByVal shop As String = "") As Object
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    Dim ws As Worksheet
    Set ws = ShByName(SH_ROSTER)
    If ws Is Nothing Then
        Set BuildAvailability = d
        Exit Function
    End If
    Dim last As Long, r As Long, c As Long, code As String, k As String
    Dim rowShop As String, activeEmployees As Object
    Set activeEmployees = EmployeeActiveMap()
    last = LastRowOf(ws, 2)
    If LastRowOf(ws, 1) > last Then last = LastRowOf(ws, 1)
    For r = 4 To last
        If HasVal(ws.Cells(r, 2).Value) And activeEmployees.exists(NormCode(CStr(ws.Cells(r, 1).Value))) Then
            rowShop = ShopName(CStr(ws.Cells(r, 4).Value))
            If Len(Trim$(shop)) = 0 Or rowShop = ShopName(shop) Then
                For c = 1 To days
                    code = ShiftCodeFromCell(ws.Cells(r, 4 + c).Value)
                    If Len(code) > 0 Then
                        If IsShiftCode(code, shifts, nSh) Then
                            k = DateKey(d0 + c - 1) & "|" & rowShop & "|" & code
                            d(k) = AsDbl(d(k)) + 1
                        End If
                    End If
                Next c
            End If
        End If
    Next r
    Set BuildAvailability = d
End Function

Private Sub WriteSummary(ByVal d0 As Date, ByVal days As Long, ByRef shifts() As ShiftRec, ByVal nSh As Long, ByVal load As Object, ByVal avail As Object, ByVal availP As Object)
    Dim ws As Worksheet
    Set ws = ShByName(SH_SUM)
    If ws Is Nothing Then Exit Sub

    ws.Cells.Clear
    ws.Cells.ClearFormats

    With ws.Cells(1, 1)
        .Value = "Сводка по сменам"
        .Font.Size = 14
        .Font.Bold = True
    End With
    With ws.Cells(2, 1)
        .Value = "Период: " & Format$(d0, "dd.mm.yyyy") & " — " & Format$(d0 + days - 1, "dd.mm.yyyy")
        .Font.Italic = True
        .Font.Color = RGB(100, 100, 100)
    End With

    Dim hdr As Variant
    hdr = Array("Дата", "Смена", "Цех", "Доступно", "Нужно", "Свободно", "Флаг")
    Dim c As Long
    For c = 0 To UBound(hdr)
        With ws.Cells(3, c + 1)
            .Value = hdr(c)
            .Font.Bold = True
            .Font.Color = RGB(255, 255, 255)
            .Interior.Color = RGB(31, 78, 121)
            .HorizontalAlignment = xlCenter
        End With
    Next c

    Dim summaryRow As Long, k As Long, j As Long, sh As Long
    Dim ShopList(1 To 2) As String
    Dim key As String, needQ As Double, haveQ As Double
    ShopList(1) = "Основной"
    ShopList(2) = "Праймер"
    summaryRow = 4
    For k = 0 To days - 1
        For j = 1 To nSh
            For sh = 1 To 2
                key = DateKey(d0 + k) & "|" & ShopList(sh) & "|" & shifts(j).code
                needQ = 0
                haveQ = 0
                If Not load Is Nothing Then needQ = AsDbl(load(key))
                If sh = 2 Then
                    If Not availP Is Nothing Then haveQ = AsDbl(availP(DateKey(d0 + k) & "|" & ShopList(sh) & "|" & shifts(j).code))
                ElseIf Not avail Is Nothing Then
                    haveQ = AsDbl(avail(DateKey(d0 + k) & "|" & ShopList(sh) & "|" & shifts(j).code))
                End If

                ws.Cells(summaryRow, 1).Value = d0 + k
                ws.Cells(summaryRow, 1).NumberFormat = "dd.mm.yyyy"
                ws.Cells(summaryRow, 2).Value = shifts(j).Name
            ws.Cells(summaryRow, 3).Value = ShopList(sh)
            ws.Cells(summaryRow, 4).Value = haveQ
                ws.Cells(summaryRow, 5).Value = needQ
                ws.Cells(summaryRow, 6).Value = haveQ - needQ
                If needQ > haveQ + 0.001 Then
                    ws.Cells(summaryRow, 7).Value = "Нехватка"
                    ws.Cells(summaryRow, 7).Interior.Color = RGB(255, 199, 206)
                    ws.Cells(summaryRow, 7).Font.Color = RGB(150, 0, 0)
                Else
                    ws.Cells(summaryRow, 7).Value = "ОК"
                    ws.Cells(summaryRow, 7).Interior.Color = RGB(226, 239, 218)
                End If
                ' прошедшие дни — серым
                If d0 + k < Date Then
                    With ws.Range(ws.Cells(summaryRow, 1), ws.Cells(summaryRow, 7))
                        .Interior.Color = RGB(242, 242, 242)
                        .Font.Color = RGB(150, 150, 150)
                    End With
                End If
                summaryRow = summaryRow + 1
            Next sh
        Next j
    Next k

    ws.Columns(1).ColumnWidth = 12
    ws.Columns(2).ColumnWidth = 14
    ws.Columns(3).ColumnWidth = 12
    ws.Columns(4).ColumnWidth = 11
    ws.Columns(5).ColumnWidth = 11
    ws.Columns(6).ColumnWidth = 11
    ws.Columns(7).ColumnWidth = 12

    If summaryRow > 4 Then
        ws.Range(ws.Cells(4, 4), ws.Cells(summaryRow - 1, 6)).NumberFormat = "0.0#"
    End If
End Sub





