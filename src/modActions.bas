Option Explicit

Public gProcListRow As Long

' ============================================================
'  Склад сырья
' ============================================================

Public Sub AddMaterial()
    gMatEditRow = 0
    frmMaterial.Show
End Sub

Public Sub EditMaterial()
    Dim ws As Worksheet, r As Long
    Set ws = ShByName(SH_MAT)
    If ws Is Nothing Then Exit Sub
    If ActiveSheet.Name <> ws.Name Then
        MsgBox "Выберите строку с сырьём на листе «" & ws.Name & "».", vbExclamation, "Сырьё"
        Exit Sub
    End If
    r = ActiveCell.Row
    If r < 4 Then
        MsgBox "Выберите строку с сырьём (начиная с 4-й).", vbExclamation, "Сырьё"
        Exit Sub
    End If
    If Len(Trim$(CStr(ws.Cells(r, 1).Value))) = 0 Then
        MsgBox "В выбранной строке нет кода сырья.", vbExclamation, "Сырьё"
        Exit Sub
    End If
    gMatEditRow = r
    frmMaterial.Show
End Sub

' Открывает форму правки для конкретной строки листа «Сырьё».
' Нужна для двойного щелчка: там нельзя полагаться на ActiveCell.
Public Sub EditMaterialRow(ByVal r As Long)
    Dim ws As Worksheet
    Set ws = ShByName(SH_MAT)
    If ws Is Nothing Then Exit Sub
    If r < 4 Then Exit Sub
    If Len(Trim$(CStr(ws.Cells(r, 1).Value))) = 0 Then Exit Sub
    gMatEditRow = r
    frmMaterial.Show
End Sub

Public Sub DeleteMaterial()
    Dim ws As Worksheet, r As Long
    Dim code As String, nm As String
    Set ws = ShByName(SH_MAT)
    If ws Is Nothing Then Exit Sub
    If ActiveSheet.Name <> ws.Name Then
        MsgBox "Выберите строку с сырьём на листе «" & ws.Name & "».", vbExclamation, "Сырьё"
        Exit Sub
    End If

    r = ActiveCell.Row
    If r < 4 Then Exit Sub
    code = Trim$(CStr(ws.Cells(r, 1).Value))
    If Len(code) = 0 Then Exit Sub
    nm = Trim$(CStr(ws.Cells(r, 2).Value))

    If MaterialUsedInRecipes(code) Then
        MsgBox "Сырьё «" & code & "» используется в рецептурах." & vbCrLf & _
               "Сначала уберите его из рецептур, потом удаляйте.", vbExclamation, "Сырьё"
        Exit Sub
    End If

    If MsgBox("Удалить сырьё «" & code & "» — " & nm & "?", _
              vbQuestion + vbYesNo, "Сырьё") <> vbYes Then Exit Sub

    ws.Rows(r).Delete
    PaintMaterials
    ws.Activate
    ws.Cells(r, 1).Select
End Sub

' Используется ли код сырья в листе «Рецептуры» (колонка B).
Public Function MaterialUsedInRecipes(ByVal code As String) As Boolean
    Dim ws As Worksheet, r As Long, last As Long
    Set ws = ShByName(SH_REC)
    If ws Is Nothing Then Exit Function
    last = LastRowOf(ws, 2)
    For r = 4 To last
        If NormCode(CStr(ws.Cells(r, 2).Value)) = NormCode(code) Then
            MaterialUsedInRecipes = True
            Exit Function
        End If
    Next r
End Function

' Сводка по складу: что ниже минимума, что кончилось, что отключено.
Public Sub CheckMaterials()
    Dim ws As Worksheet, r As Long, last As Long
    Dim code As String, nm As String
    Dim q As Double, mn As Double, isActive As Boolean
    Dim below As String, zero As String, off As String
    Dim n As Long

    Set ws = ShByName(SH_MAT)
    If ws Is Nothing Then Exit Sub
    last = LastRowOf(ws, 1)
    If last < 4 Then
        MsgBox "Список сырья пуст.", vbInformation, "Сырьё"
        Exit Sub
    End If

    For r = 4 To last
        code = Trim$(CStr(ws.Cells(r, 1).Value))
        If Len(code) > 0 Then
            n = n + 1
            nm = Trim$(CStr(ws.Cells(r, 2).Value))
            q = AsDbl(ws.Cells(r, 4).Value, 0)
            mn = AsDbl(ws.Cells(r, 5).Value, 0)
            isActive = (NormCode(CStr(ws.Cells(r, 6).Value)) <> "НЕТ")
            If q <= 0 Then
                zero = AddMsg(zero, code & " — " & nm)
            ElseIf mn > 0 And q < mn Then
                below = AddMsg(below, code & " — " & nm & ": " & NumText(q) & " < " & NumText(mn))
            End If
            If Not isActive Then off = AddMsg(off, code & " — " & nm)
        End If
    Next r

    If n = 0 Then
        MsgBox "Список сырья пуст.", vbInformation, "Сырьё"
        Exit Sub
    End If

    If Len(below) = 0 And Len(zero) = 0 Then
        MsgBox "Все остатки в норме. Позиций в списке: " & n & ".", vbInformation, "Сырьё"
        Exit Sub
    End If

    Dim msg As String
    If Len(zero) > 0 Then msg = AddMsg(msg, "Кончилось:" & vbCrLf & zero)
    If Len(below) > 0 Then msg = AddMsg(msg, "Ниже минимума:" & vbCrLf & below)
    If Len(off) > 0 Then msg = AddMsg(msg, "Отключено (не участвует в расчётах):" & vbCrLf & off)
    MsgBox msg, vbExclamation, "Сырьё: остатки"
End Sub

' Красит лист «Сырьё»: ниже минимума — красным, неактивные — серым.
Public Sub PaintMaterials()
    Dim ws As Worksheet, r As Long, last As Long
    Dim code As String, q As Double, mn As Double, isActive As Boolean
    Dim band As Range

    Set ws = ShByName(SH_MAT)
    If ws Is Nothing Then Exit Sub
    last = LastRowOf(ws, 1)
    If last < 4 Then Exit Sub

    Application.ScreenUpdating = False
    For r = 4 To last
        code = Trim$(CStr(ws.Cells(r, 1).Value))
        Set band = ws.Range(ws.Cells(r, 1), ws.Cells(r, 7))
        If Len(code) = 0 Then
            band.Font.ColorIndex = xlAutomatic
            ws.Cells(r, 4).Interior.ColorIndex = xlNone
        Else
            q = AsDbl(ws.Cells(r, 4).Value, 0)
            mn = AsDbl(ws.Cells(r, 5).Value, 0)
            isActive = (NormCode(CStr(ws.Cells(r, 6).Value)) <> "НЕТ")

            If isActive Then
                band.Font.ColorIndex = xlAutomatic
            Else
                band.Font.Color = RGB(150, 150, 150)
            End If

            If mn > 0 And q < mn Then
                ws.Cells(r, 4).Interior.Color = RGB(255, 199, 206)
                ws.Cells(r, 4).Font.Color = RGB(156, 0, 6)
            Else
                ws.Cells(r, 4).Interior.ColorIndex = xlNone
            End If
        End If
    Next r
    Application.ScreenUpdating = True
End Sub

' Приводит вставленные вручную строки к единому виду:
' код — заглавными без пробелов по краям, «Активен» — «Да», если пусто.
Public Sub NormalizeMaterials(ByVal Target As Range)
    Dim ws As Worksheet, c As Range, r As Long
    Dim v As Variant, lastRow As Long
    Dim prevEvents As Boolean

    Set ws = ShByName(SH_MAT)
    If ws Is Nothing Then Exit Sub

    ' Возвращаем прежнее значение, иначе вызов из расчёта включит события посреди работы.
    prevEvents = Application.EnableEvents
    Application.EnableEvents = False
    On Error GoTo Done

    For Each c In Target.Cells
        If c.Row >= 4 Then
            If c.Column = 1 Then
                v = c.Value
                If HasVal(v) Then
                    If CStr(v) <> UCase$(Trim$(CStr(v))) Then
                        c.Value = UCase$(Trim$(CStr(v)))
                    End If
                End If
            End If
        End If
    Next c

    ' «Активен» по умолчанию, даже если вставили только колонки A:B
    lastRow = Target.Row + Target.Rows.Count - 1
    If lastRow > 10000 Then lastRow = 10000
    For r = Target.Row To lastRow
        If r >= 4 Then
            If HasVal(ws.Cells(r, 1).Value) Then
                If Len(Trim$(CStr(ws.Cells(r, 6).Value))) = 0 Then
                    ws.Cells(r, 6).Value = "Да"
                End If
            End If
        End If
    Next r

Done:
    Application.EnableEvents = prevEvents
End Sub


' Обёртки без аргументов для кнопок палитры.
' Excel 2013 не передаёт аргумент из строки OnAction вида 'MarkSel "Д"',
' поэтому кнопка привязана к этим процедурам.
Public Sub MarkDay()
    MarkSel "Д"
End Sub

Public Sub MarkNight()
    MarkSel "Н"
End Sub

Public Sub MarkOff()
    MarkSel "В"
End Sub

Public Sub MarkSick()
    MarkSel "Б"
End Sub

Public Sub MarkVac()
    MarkSel "О"
End Sub

Public Sub MarkStudy()
    MarkSel "С"
End Sub


Public Sub RunAll()
    On Error GoTo EH
    Dim prevScreen As Boolean, prevEvents As Boolean
    Dim prevCalc As XlCalculation, prevSuppress As Boolean

    ' Запоминаем состояние приложения: расчёт зовут и из форм, и из кнопок.
    prevScreen = True
    prevEvents = True
    prevCalc = xlCalculationAutomatic
    prevSuppress = gSuppressRedraw
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    prevCalc = Application.Calculation

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual
    ' Пока идёт расчёт, лист «Процессы» не должен перерисовывать Гант
    ' на каждую запись в ячейку — иначе каждая запись стоит около 10 секунд.
    gSuppressRedraw = True

    UpdatePlanningHorizon
    If Compute() Then
        HighlightCompletedProcesses
        DrawGantt
    End If

    gSuppressRedraw = prevSuppress
    Application.Calculation = prevCalc
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub

EH:
    gSuppressRedraw = prevSuppress
    Application.Calculation = prevCalc
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    MsgBox "Ошибка: " & Err.Description, vbCritical, "Планировщик"
End Sub

Public Sub ClearGantt()
    On Error GoTo EH
    Dim ws As Worksheet, wsP As Worksheet, last As Long
    Set ws = ShByName(SH_GANTT)
    If ws Is Nothing Then Exit Sub
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    On Error Resume Next
    ws.UsedRange.UnMerge
    On Error GoTo EH
    ws.UsedRange.Clear
    ws.Cells.ClearComments
    With ws.Cells(1, 4)
        .Value = "Нажмите «Пересчитать и построить» на листе «Процессы»"
        .Font.Size = 12
        .Font.Italic = True
        .Font.Color = RGB(120, 120, 120)
    End With

    ' сброс результатов расчёта: длительность, конец, статус, сообщение
    Set wsP = ShByName(SH_PROC)
    If Not wsP Is Nothing Then
        last = LastRowOf(wsP, 1)
        If LastRowOf(wsP, 4) > last Then last = LastRowOf(wsP, 4)
        If LastRowOf(wsP, 5) > last Then last = LastRowOf(wsP, 5)
        ClearResults wsP, last
    End If

    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Exit Sub
EH:
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    MsgBox "Ошибка: " & Err.Description, vbCritical, "Планировщик"
End Sub

' Открывает окно выбора даты и времени и пишет результат в колонку «Начало»
Public Sub EnterDateTime()
    On Error GoTo EH
    Dim ws As Worksheet, cell As Range, f As frmDateTime
    Set ws = ShByName(SH_PROC)
    If ws Is Nothing Then Exit Sub
    If ActiveSheet.Name <> SH_PROC Then ws.Activate
    Set cell = Selection.Cells(1, 1)
    If cell.Row < 4 Then Set cell = ws.Cells(4, 8)
    Set cell = ws.Cells(cell.Row, 8)
    Set f = New frmDateTime
    Set f.TargetCell = cell
    f.Show
    Exit Sub
EH:
    MsgBox "Не удалось открыть окно даты: " & Err.Description, vbExclamation, "Планировщик"
End Sub

' ---------- форма процесса ----------

' Новый процесс: ID и цвет система подставит сама
Public Sub AddProc()
    On Error GoTo EH
    Dim ws As Worksheet
    Set ws = ShByName(SH_PROC)
    If ws Is Nothing Then Exit Sub
    If ActiveSheet.Name <> SH_PROC Then ws.Activate
    gProcEditRow = 0
    gProcCommentOnly = False
    frmProc.Show
    Exit Sub
EH:
    MsgBox "Не удалось открыть форму процесса: " & Err.Description, vbExclamation, "Процесс"
End Sub

' Изменение строки: для ремонта открывается форма ремонта, для процесса — форма процесса.
Public Sub EditProc()
    On Error GoTo EH
    Dim ws As Worksheet, r As Long
    Set ws = ShByName(SH_PROC)
    If ws Is Nothing Then Exit Sub
    If ActiveSheet.Name <> SH_PROC Then ws.Activate
    r = Selection.Cells(1, 1).Row
    If r < 4 Then
        MsgBox "Выделите строку процесса в списке <Процессы>.", vbInformation, "Процессы"
        Exit Sub
    End If
    If IsRepairRow(ws, r) Then
        ShowRepairForm r
        Exit Sub
    End If
    gProcEditRow = r
    gProcCommentOnly = IsProcessLockedByCompletion(ws, r, False)
    gProcPresetLine = ""
    gProcPresetStart = 0
    gProcPresetAuto = True
    frmProc.Show
    Exit Sub
EH:
    MsgBox "Не удалось открыть процесс: " & Err.Description, vbExclamation, "Процессы"
End Sub

' Красит выделенный диапазон «Графика» выбранным кодом.
' Работает пакетно: значения — одной операцией, заливка — участками одного цвета,
' поэтому большой выделенный блок (несколько сотрудников ? несколько дней) ставится быстро.
Public Sub MarkSel(ByVal code As String)
    On Error GoTo EH
    Dim ws As Worksheet, area As Range
    Dim shifts() As ShiftRec, nSh As Long, i As Long
    Dim colr As Long, isShift As Boolean, hol As Object, dt As Date
    Dim r0 As Long, r1 As Long, c0 As Long, c1 As Long
    Set ws = ShByName(SH_ROSTER)
    If ws Is Nothing Then Exit Sub
    ReadShifts ShByName(SH_SHIFT), shifts, nSh
    Set hol = HolidaysCache()
    colr = 0
    isShift = False
    For i = 1 To nSh
        If shifts(i).code = NormCode(code) Then
            colr = shifts(i).Color
            isShift = True
        End If
    Next i

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    On Error Resume Next
    Application.Calculation = xlCalculationManual
    On Error GoTo EH

    For Each area In Selection.areas
        r0 = area.Row
        c0 = area.Column
        r1 = area.Row + area.Rows.Count - 1
        c1 = area.Column + area.Columns.Count - 1
        If r0 < 4 Then r0 = 4
        If c0 < ROSTER_FIRST_DAY Then c0 = ROSTER_FIRST_DAY
        If r1 >= r0 And c1 >= c0 Then
            PaintBlock ws, r0, r1, c0, c1, code, isShift, colr, hol
        End If
    Next area

    On Error Resume Next
    Application.Calculation = xlCalculationAutomatic
    On Error GoTo EH
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Exit Sub
EH:
    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    MsgBox "Не удалось закрасить: " & Err.Description, vbExclamation, "График"
End Sub

' Один прямоугольник «Графика»: значения + заливка участками
Private Sub PaintBlock(ByVal ws As Worksheet, ByVal r0 As Long, ByVal r1 As Long, _
        ByVal c0 As Long, ByVal c1 As Long, ByVal code As String, ByVal isShift As Boolean, _
        ByVal shiftColor As Long, ByVal hol As Object)
    Dim rng As Range, dt As Date, c As Long, r As Long
    Dim isOff As Boolean, dayOff As Object
    Dim parts As Object, key As String, idx As Long

    ' --- значения и выравнивание одной операцией
    Set rng = ws.Range(ws.Cells(r0, c0), ws.Cells(r1, c1))
    If Len(code) = 0 Then
        rng.ClearContents
    Else
        rng.Value = code
    End If
    rng.HorizontalAlignment = xlCenter

    If Len(code) = 0 Then
        For c = c0 To c1
            If IsDate(ws.Cells(3, c).Value) Then
                If IsDayOff(CDate(ws.Cells(3, c).Value), hol) Then
                    ws.Range(ws.Cells(r0, c), ws.Cells(r1, c)).Interior.Color = OffDayColor()
                Else
                    ws.Range(ws.Cells(r0, c), ws.Cells(r1, c)).Interior.Pattern = xlNone
                End If
            End If
        Next c
        Exit Sub
    End If

    If isShift Then
        rng.Interior.Color = shiftColor
        Exit Sub
    End If

    ' --- всё, кроме смен: выходной/праздник — фон выходного, будний день — серый
    ' собираем список будних дней (их просто залить серым одной операцией)
    Set parts = CreateObject("Scripting.Dictionary")
    For c = c0 To c1
        dt = 0
        If IsDate(ws.Cells(3, c).Value) Then dt = CDate(ws.Cells(3, c).Value)
        If dt > 0 Then
            If IsDayOff(dt, hol) Then
                key = "OFF"
            Else
                key = "WORK"
            End If
        Else
            key = "WORK"
        End If
        If parts.exists(key) Then
            parts(key) = parts(key) & "," & CStr(c)
        Else
            parts(key) = CStr(c)
        End If
    Next c

    If parts.exists("WORK") Then
        ApplyCols ws, parts("WORK"), r0, r1, RGB(242, 242, 242)
    End If
    If parts.exists("OFF") Then
        ApplyCols ws, parts("OFF"), r0, r1, OffDayColor()
    End If
End Sub

' Заливает указанные колонки (список "5,6,7") в строках r0..r1; соседние колонки — одним диапазоном
Private Sub ApplyCols(ByVal ws As Worksheet, ByVal list As String, ByVal r0 As Long, ByVal r1 As Long, ByVal colr As Long)
    Dim arr() As String, i As Long, c As Long, prev As Long, startC As Long
    If Len(list) = 0 Then Exit Sub
    arr = Split(list, ",")
    startC = CLng(arr(0))
    prev = startC
    For i = 1 To UBound(arr)
        c = CLng(arr(i))
        If c <> prev + 1 Then
            ws.Range(ws.Cells(r0, startC), ws.Cells(r1, prev)).Interior.Color = colr
            startC = c
        End If
        prev = c
    Next i
    ws.Range(ws.Cells(r0, startC), ws.Cells(r1, prev)).Interior.Color = colr
End Sub

' Очищает выделенный диапазон «Графика», выходные снова бледно-оранжевые
Public Sub ClearSel()
    On Error GoTo EH
    Dim ws As Worksheet, area As Range, hol As Object
    Dim r0 As Long, r1 As Long, c0 As Long, c1 As Long
    Set ws = ShByName(SH_ROSTER)
    If ws Is Nothing Then Exit Sub
    Set hol = HolidaysCache()
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    For Each area In Selection.areas
        r0 = area.Row
        c0 = area.Column
        r1 = area.Row + area.Rows.Count - 1
        c1 = area.Column + area.Columns.Count - 1
        If r0 < 4 Then r0 = 4
        If c0 < ROSTER_FIRST_DAY Then c0 = ROSTER_FIRST_DAY
        If r1 >= r0 And c1 >= c0 Then
            PaintBlock ws, r0, r1, c0, c1, "", False, 0, hol
        End If
    Next area
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Exit Sub
EH:
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    MsgBox "Не удалось очистить: " & Err.Description, vbExclamation, "График"
End Sub

' ---------- сотрудники: новые люди попадают в «График» ----------
Public Function SyncRoster() As Long
    On Error GoTo EH
    Dim wsE As Worksheet, wsR As Worksheet
    Set wsE = ShByName(SH_EMP)
    Set wsR = ShByName(SH_ROSTER)
    If wsE Is Nothing Or wsR Is Nothing Then Exit Function

    Dim days As Long, lastE As Long, lastR As Long, r As Long, dst As Long, added As Long
    Dim id As String, nm As String, team As String, shop As String
    Dim dayData As Variant, dayIdx As Long
    Dim employeeIds As Object, rosterRows As Object, keepData As Object, oldId As String, rr As Long
    Set employeeIds = CreateObject("Scripting.Dictionary")
    days = HorizonDays()
    If days < 1 Then days = 1

    lastE = LastRowOf(wsE, 1)
    lastR = LastRowOf(wsR, 2)
    If LastRowOf(wsR, 1) > lastR Then lastR = LastRowOf(wsR, 1)
    If lastR < 3 Then lastR = 3
    Dim prevScreen As Boolean, prevEvents As Boolean
    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    For r = 4 To lastE
        id = NormCode(CStr(wsE.Cells(r, 1).Value))
        If Len(id) > 0 Then employeeIds(id) = True
    Next r

    Set keepData = CreateObject("Scripting.Dictionary")
    For rr = 4 To lastR
        oldId = NormCode(CStr(wsR.Cells(rr, 1).Value))
        If Len(oldId) > 0 And employeeIds.exists(oldId) Then
            keepData(oldId) = wsR.Range(wsR.Cells(rr, ROSTER_FIRST_DAY), _
                wsR.Cells(rr, ROSTER_FIRST_DAY + days - 1)).Value
        End If
    Next rr
    For rr = lastR To 4 Step -1
        oldId = NormCode(CStr(wsR.Cells(rr, 1).Value))
        If Len(oldId) > 0 Then
            If Not employeeIds.exists(oldId) Then wsR.Rows(rr).Delete
        End If
    Next rr

    Set rosterRows = CreateObject("Scripting.Dictionary")
    lastR = LastRowOf(wsR, 2)
    If LastRowOf(wsR, 1) > lastR Then lastR = LastRowOf(wsR, 1)
    If lastR < 3 Then lastR = 3
    For r = 4 To lastR
        id = NormCode(CStr(wsR.Cells(r, 1).Value))
        If Len(id) > 0 Then rosterRows(id) = r
    Next r

    For r = 4 To lastE
        id = Trim$(CStr(wsE.Cells(r, 1).Value))
        If Len(id) > 0 Then
            nm = Trim$(CStr(wsE.Cells(r, 2).Value))
            team = Trim$(CStr(wsE.Cells(r, 4).Value))
            shop = Trim$(CStr(wsE.Cells(r, 5).Value))
            If Len(shop) = 0 Then shop = ShopForTeam(team)
            If rosterRows.exists(NormCode(id)) Then
                dst = CLng(rosterRows(NormCode(id)))
            Else
                lastR = lastR + 1
                dst = lastR
                wsR.Cells(dst, 1).Value = id
                wsR.Cells(dst, 1).Font.Bold = True
                With wsR.Range(wsR.Cells(dst, 1), wsR.Cells(dst, ROSTER_FIRST_DAY + days - 1))
                    .Borders.LineStyle = xlContinuous
                    .Borders.Color = RGB(210, 210, 210)
                End With
                rosterRows(NormCode(id)) = dst
                added = added + 1
            End If
            wsR.Cells(dst, 2).Value = nm
            wsR.Cells(dst, ROSTER_SHIFT_COL).Value = team
            wsR.Cells(dst, ROSTER_SHOP_COL).Value = shop
            PaintTeamCell wsR.Cells(dst, ROSTER_SHIFT_COL), team
            If keepData.exists(NormCode(id)) Then
                dayData = keepData(NormCode(id))
                If IsArray(dayData) Then
                    For dayIdx = 1 To days
                        wsR.Cells(dst, ROSTER_FIRST_DAY + dayIdx - 1).Value = dayData(1, dayIdx)
                    Next dayIdx
                End If
            End If
        End If
    Next r

    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    SyncRoster = added
    Exit Function
EH:
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    SyncRoster = added
End Function

' Подкраска ячейки «№ смены» цветом бригады с «Настроек»
Public Sub PaintTeamCell(ByVal cell As Range, ByVal team As String)
    Dim clr As Long
    If cell Is Nothing Then Exit Sub
    clr = TeamColor(team)
    If clr <> 0 Then
        cell.Interior.Color = clr
    Else
        cell.Interior.Pattern = xlNone
    End If
End Sub

' ---------- формы продукта и сотрудника ----------

Public Sub AddProduct()
    Dim ws As Worksheet
    Set ws = ShByName(SH_PROD)
    If ws Is Nothing Then Exit Sub
    If ActiveSheet.Name <> SH_PROD Then ws.Activate
    gProdEditRow = 0
    frmProduct.Show
End Sub

Public Sub DeleteProduct()
    Dim ws As Worksheet, r As Long
    Set ws = ShByName(SH_PROD)
    If ws Is Nothing Then Exit Sub
    If ActiveSheet.Name <> SH_PROD Then ws.Activate
    r = Selection.Cells(1, 1).Row
    If r < 4 Or Not HasVal(ws.Cells(r, 1).Value) Then
        MsgBox "Выделите строку продукта.", vbInformation, "Продукт"
        Exit Sub
    End If
    If MsgBox("Удалить продукт «" & CStr(ws.Cells(r, 2).Value) & "»?", _
              vbQuestion + vbYesNo, "Продукт") <> vbYes Then Exit Sub
    ws.Rows(r).Delete
End Sub

Public Sub EditProduct()
    Dim ws As Worksheet, r As Long
    Set ws = ShByName(SH_PROD)
    If ws Is Nothing Then Exit Sub
    If ActiveSheet.Name <> SH_PROD Then ws.Activate
    r = Selection.Cells(1, 1).Row
    If r < 4 Or Not HasVal(ws.Cells(r, 1).Value) Then
        MsgBox "Поставьте курсор на строку продукта и нажмите «Изменить».", vbInformation, "Продукт"
        Exit Sub
    End If
    gProdEditRow = r
    gProdBaseRow = 0
    frmProduct.Show
End Sub

' Новый продукт на основе выделенного: форма открывается с его данными
Public Sub CloneProduct()
    Dim ws As Worksheet, r As Long
    Set ws = ShByName(SH_PROD)
    If ws Is Nothing Then Exit Sub
    If ActiveSheet.Name <> SH_PROD Then ws.Activate
    r = Selection.Cells(1, 1).Row
    If r < 4 Or Not HasVal(ws.Cells(r, 1).Value) Then
        MsgBox "Выделите строку продукта, на основе которого создать новый.", vbInformation, "Продукт"
        Exit Sub
    End If
    gProdEditRow = 0
    gProdBaseRow = r
    frmProduct.Show
End Sub

Public Sub AddEmployee()
    Dim ws As Worksheet
    Set ws = ShByName(SH_EMP)
    If ws Is Nothing Then Exit Sub
    If ActiveSheet.Name <> SH_EMP Then ws.Activate
    gEmpEditRow = 0
    frmEmployee.Show
End Sub

Public Sub DeleteEmployee()
    Dim ws As Worksheet, r As Long
    Set ws = ShByName(SH_EMP)
    If ws Is Nothing Then Exit Sub
    If ActiveSheet.Name <> SH_EMP Then ws.Activate
    r = Selection.Cells(1, 1).Row
    If r < 4 Or Not HasVal(ws.Cells(r, 1).Value) Then
        MsgBox "Выделите строку сотрудника.", vbInformation, "Сотрудник"
        Exit Sub
    End If
    If MsgBox("Удалить сотрудника «" & CStr(ws.Cells(r, 2).Value) & "»? Строка графика также будет удалена.", _
              vbQuestion + vbYesNo, "Сотрудник") <> vbYes Then Exit Sub
    ws.Rows(r).Delete
    SyncRoster
    RepaintRoster
End Sub

Public Sub EditEmployee()
    Dim ws As Worksheet, r As Long
    Set ws = ShByName(SH_EMP)
    If ws Is Nothing Then Exit Sub
    If ActiveSheet.Name <> SH_EMP Then ws.Activate
    r = Selection.Cells(1, 1).Row
    If r < 4 Or Not HasVal(ws.Cells(r, 1).Value) Then
        MsgBox "Поставьте курсор на строку сотрудника и нажмите «Изменить».", vbInformation, "Сотрудник"
        Exit Sub
    End If
    gEmpEditRow = r
    frmEmployee.Show
End Sub

' Кнопка «Сортировка» на «Процессах»: по дате и времени начала
Public Sub SortProcesses()
    On Error GoTo EH
    Dim ws As Worksheet, last As Long, r As Long, n As Long, i As Long, j As Long
    Dim rows() As Long, keys() As Double, tmp As Long, tk As Double
    Dim stColor() As Long, stFont() As Long, stFill() As Boolean
    Set ws = ShByName(SH_PROC)
    If ws Is Nothing Then Exit Sub
    If ActiveSheet.Name <> SH_PROC Then ws.Activate
    last = LastProcRow(ws)
    If last < 4 Then Exit Sub

    n = 0
    ReDim rows(1 To last - 3)
    ReDim keys(1 To last - 3)
    ReDim stColor(1 To last - 3)
    ReDim stFont(1 To last - 3)
    ReDim stFill(1 To last - 3)
    For r = 4 To last
        If HasVal(ws.Cells(r, 4).Value) Or HasVal(ws.Cells(r, 5).Value) Then
            n = n + 1
            rows(n) = r
            keys(n) = ProcStartKey(ws.Cells(r, 8).Value)
            stColor(n) = ws.Cells(r, 16).Interior.Color
            stFont(n) = ws.Cells(r, 16).Font.Color
            stFill(n) = (ws.Cells(r, 16).Interior.Pattern <> xlNone)
        End If
    Next r
    If n < 2 Then Exit Sub

    ' сортировка вставками по ключу (процессы без даты — в конец)
    Dim tkC As Long, tkF As Long, tkFll As Boolean
    For i = 2 To n
        tmp = rows(i)
        tk = keys(i)
        tkC = stColor(i)
        tkF = stFont(i)
        tkFll = stFill(i)
        j = i - 1
        Do While j >= 1
            If keys(j) > tk Then
                rows(j + 1) = rows(j)
                keys(j + 1) = keys(j)
                stColor(j + 1) = stColor(j)
                stFont(j + 1) = stFont(j)
                stFill(j + 1) = stFill(j)
                j = j - 1
            Else
                Exit Do
            End If
        Loop
        rows(j + 1) = tmp
        keys(j + 1) = tk
        stColor(j + 1) = tkC
        stFont(j + 1) = tkF
        stFill(j + 1) = tkFll
    Next i

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Dim buf As Variant, outArr As Variant
    ReDim buf(1 To n, 1 To 23)
    ReDim outArr(1 To n, 1 To 23)
    For i = 1 To n
        buf = ws.Range(ws.Cells(rows(i), 1), ws.Cells(rows(i), 23)).Value
        For j = 1 To 23
            outArr(i, j) = buf(1, j)
        Next j
    Next i
    ws.Range(ws.Cells(4, 1), ws.Cells(3 + n, 23)).Value = outArr
    If 4 + n <= last Then
        ws.Range(ws.Cells(4 + n, 1), ws.Cells(last, 23)).ClearContents
        ws.Range(ws.Cells(4 + n, 16), ws.Cells(last, 16)).Interior.Pattern = xlNone
        ws.Range(ws.Cells(4 + n, 12), ws.Cells(last, 12)).Interior.Pattern = xlNone
    End If
    ' фон «Статуса» переезжает вместе со своей строкой
    For i = 1 To n
        With ws.Cells(3 + i, 16)
            If stFill(i) Then
                .Interior.Color = stColor(i)
            Else
                .Interior.Pattern = xlNone
            End If
            .Font.Color = stFont(i)
        End With
    Next i
    ' ячейка «Цвет» тоже переезжает: красим по индексу палитры из строки
    RepaintProcColors ws, 4, 3 + n
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    ws.Cells(4, 1).Select
    Exit Sub
EH:
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    MsgBox "Не удалось отсортировать: " & Err.Description, vbExclamation, "Процессы"
End Sub

' Сортировка по линиям: сначала код линии, внутри линии — по времени начала.
' Процессы без линии — в конце.
Public Sub SortProcByLine()
    On Error GoTo EH
    Dim ws As Worksheet, last As Long, r As Long, n As Long, i As Long, j As Long
    Dim rows() As Long, keys() As Double, lineKeys() As String
    Dim tmp As Long, tk As Double, tmpS As String
    Dim stColor() As Long, stFont() As Long, stFill() As Boolean
    Set ws = ShByName(SH_PROC)
    If ws Is Nothing Then Exit Sub
    If ActiveSheet.Name <> SH_PROC Then ws.Activate
    last = LastProcRow(ws)
    If last < 4 Then Exit Sub

    n = 0
    ReDim rows(1 To last - 3)
    ReDim keys(1 To last - 3)
    ReDim lineKeys(1 To last - 3)
    ReDim stColor(1 To last - 3)
    ReDim stFont(1 To last - 3)
    ReDim stFill(1 To last - 3)
    For r = 4 To last
        If HasVal(ws.Cells(r, 4).Value) Or HasVal(ws.Cells(r, 5).Value) Then
            n = n + 1
            rows(n) = r
            lineKeys(n) = NormCode(CStr(ws.Cells(r, 4).Value))
            If Len(lineKeys(n)) = 0 Then
                lineKeys(n) = "~"
            Else
                lineKeys(n) = "0" & lineKeys(n)
            End If
            keys(n) = ProcStartKey(ws.Cells(r, 8).Value)
            stColor(n) = ws.Cells(r, 16).Interior.Color
            stFont(n) = ws.Cells(r, 16).Font.Color
            stFill(n) = (ws.Cells(r, 16).Interior.Pattern <> xlNone)
        End If
    Next r
    If n < 2 Then Exit Sub

    Dim tkC As Long, tkF As Long, tkFll As Boolean
    For i = 2 To n
        tmp = rows(i)
        tk = keys(i)
        tmpS = lineKeys(i)
        tkC = stColor(i)
        tkF = stFont(i)
        tkFll = stFill(i)
        j = i - 1
        Do While j >= 1
            If lineKeys(j) > tmpS Or (lineKeys(j) = tmpS And keys(j) > tk) Then
                rows(j + 1) = rows(j)
                keys(j + 1) = keys(j)
                lineKeys(j + 1) = lineKeys(j)
                stColor(j + 1) = stColor(j)
                stFont(j + 1) = stFont(j)
                stFill(j + 1) = stFill(j)
                j = j - 1
            Else
                Exit Do
            End If
        Loop
        rows(j + 1) = tmp
        keys(j + 1) = tk
        lineKeys(j + 1) = tmpS
        stColor(j + 1) = tkC
        stFont(j + 1) = tkF
        stFill(j + 1) = tkFll
    Next i

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Dim buf As Variant, outArr As Variant
    ReDim buf(1 To n, 1 To 23)
    ReDim outArr(1 To n, 1 To 23)
    For i = 1 To n
        buf = ws.Range(ws.Cells(rows(i), 1), ws.Cells(rows(i), 23)).Value
        For j = 1 To 23
            outArr(i, j) = buf(1, j)
        Next j
    Next i
    ws.Range(ws.Cells(4, 1), ws.Cells(3 + n, 23)).Value = outArr
    If 4 + n <= last Then
        ws.Range(ws.Cells(4 + n, 1), ws.Cells(last, 23)).ClearContents
        ws.Range(ws.Cells(4 + n, 16), ws.Cells(last, 16)).Interior.Pattern = xlNone
        ws.Range(ws.Cells(4 + n, 12), ws.Cells(last, 12)).Interior.Pattern = xlNone
    End If
    ' фон «Статуса» переезжает вместе со своей строкой
    For i = 1 To n
        With ws.Cells(3 + i, 16)
            If stFill(i) Then
                .Interior.Color = stColor(i)
            Else
                .Interior.Pattern = xlNone
            End If
            .Font.Color = stFont(i)
        End With
    Next i
    ' ячейка «Цвет» тоже переезжает: красим по индексу палитры из строки
    RepaintProcColors ws, 4, 3 + n
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    ws.Cells(4, 1).Select
    Exit Sub
EH:
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    MsgBox "Не удалось отсортировать: " & Err.Description, vbExclamation, "Процессы"
End Sub

' Удалить процесс из выделенной строки (с подтверждением)
Public Sub DeleteProc()
    On Error GoTo EH
    Dim ws As Worksheet, r As Long, id As String
    Set ws = ShByName(SH_PROC)
    If ws Is Nothing Then Exit Sub
    If ActiveSheet.Name <> SH_PROC Then ws.Activate
    r = Selection.Cells(1, 1).Row
    If r < 4 Or Not HasVal(ws.Cells(r, 4).Value) Then
        MsgBox "Выделите строку процесса.", vbInformation, "Процесс"
        Exit Sub
    End If
    If IsProcessLockedByCompletion(ws, r) Then
        MsgBox "Завершённый процесс нельзя удалить.", vbInformation, "Процесс"
        Exit Sub
    End If
    id = Trim$(CStr(ws.Cells(r, 1).Value))
    If Len(id) = 0 Then id = Trim$(CStr(ws.Cells(r, 2).Value))
    If MsgBox("Удалить процесс «" & id & "»?", vbQuestion + vbYesNo, "Процесс") <> vbYes Then Exit Sub
    ws.Rows(r).Delete
    Exit Sub
EH:
    MsgBox "Не удалось удалить процесс: " & Err.Description, vbExclamation, "Процесс"
End Sub

Private Function ProcStartKey(ByVal v As Variant) As Double
    If IsDate(v) Then
        ProcStartKey = CDbl(CDate(v))
    ElseIf IsNumeric(v) Then
        If CDbl(v) > 1000 Then ProcStartKey = CDbl(v) Else ProcStartKey = 1E+15
    Else
        ProcStartKey = 1E+15
    End If
End Function

' Кнопка «Обновить» на «Сотрудниках»: подтянуть в «График» и перекрасить
Public Sub UpdateRoster()
    On Error GoTo EH
    Dim n As Long
    Application.ScreenUpdating = False
    ResetHolidays
    n = SyncRoster()
    RepaintRoster
    Application.ScreenUpdating = True
    If n > 0 Then
        MsgBox "Добавлено в «График»: " & n & ".", vbInformation, "График смен"
    Else
        MsgBox "Новых сотрудников нет — «График» уже полный.", vbInformation, "График смен"
    End If
    Exit Sub
EH:
    Application.ScreenUpdating = True
    MsgBox "Не удалось обновить «График»: " & Err.Description, vbExclamation, "График смен"
End Sub

' Кнопка «Обновить и пересчитать» на листе «График»:
' подтягивает новых сотрудников, перекрашивает график и пересчитывает процесс/Гант
Public Sub UpdateRosterAndRun()
    On Error GoTo EH
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    ResetHolidays
    SyncRoster
    Application.EnableEvents = True
    RepaintRoster
    Application.ScreenUpdating = True
    RunAll
    Exit Sub
EH:
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    MsgBox "Не удалось обновить и пересчитать: " & Err.Description, vbExclamation, "График смен"
End Sub

' Перерисовываем Гант только по прямой просьбе пользователя.
' Во время массового расчёта и сортировок флаг gSuppressRedraw запрещает это:
' иначе каждая запись в ячейку «Процессы» запускает полную отрисовку (~10 сек).
Public Sub RefreshGanttIfDrawn()
    Dim wsG As Worksheet
    On Error Resume Next
    If gSuppressRedraw Then Exit Sub
    Set wsG = ShByName(SH_GANTT)
    If wsG Is Nothing Then Exit Sub
    If InStr(1, CStr(wsG.Cells(1, 1).Value), "Диаграмма") > 0 Then
        RunAll
    ElseIf InStr(1, CStr(wsG.Cells(1, 4).Value), "Диаграмма") > 0 Then
        RunAll
    End If
    On Error GoTo 0
End Sub

' Кто из «Сотрудников» активен: словарь нормализованных ID
Public Function EmployeeActiveMap() As Object
    Dim ws As Worksheet, r As Long, last As Long, id As String
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    Set ws = ShByName(SH_EMP)
    If ws Is Nothing Then
        Set EmployeeActiveMap = d
        Exit Function
    End If
    last = LastRowOf(ws, 1)
    For r = 4 To last
        id = Trim$(CStr(ws.Cells(r, 1).Value))
        If Len(id) > 0 Then
            If NormCode(CStr(ws.Cells(r, 6).Value)) <> "НЕТ" Then d(NormCode(id)) = True
        End If
    Next r
    Set EmployeeActiveMap = d
End Function

' ---------- праздники: добавить / удалить ----------
Public Function AddHolidayAt(ByVal dt As Date, ByVal nm As String) As Boolean
    On Error GoTo EH
    Dim ws As Worksheet, r As Long, last As Long, pos As Long
    Set ws = ShByName(SH_HOL)
    If ws Is Nothing Then Exit Function

    Application.ScreenUpdating = False
    Application.EnableEvents = False

    last = LastRowOf(ws, 1)
    If last < 3 Then last = 3
    pos = 0
    For r = 4 To last
        If IsDate(ws.Cells(r, 1).Value) Then
            If DateOnlyKey(CDate(ws.Cells(r, 1).Value)) = DateOnlyKey(dt) Then
                Application.EnableEvents = True
                Application.ScreenUpdating = True
                MsgBox "Такая дата уже есть: " & Format$(dt, "dd.mm.yyyy"), vbExclamation, "Праздники"
                Exit Function
            ElseIf CDate(ws.Cells(r, 1).Value) > dt Then
                pos = r
                Exit For
            End If
        End If
    Next r
    If pos = 0 Then
        pos = last + 1
    Else
        ws.Rows(pos).Insert
    End If

    With ws.Cells(pos, 1)
        .Value = Int(CDbl(dt))
        .NumberFormat = "dd.mm.yyyy"
        .HorizontalAlignment = xlCenter
    End With
    ws.Cells(pos, 2).Value = nm
    ws.Range(ws.Cells(pos, 1), ws.Cells(pos, 2)).Borders.LineStyle = xlContinuous
    ws.Range(ws.Cells(pos, 1), ws.Cells(pos, 2)).Borders.Color = RGB(210, 210, 210)

    Application.EnableEvents = True
    Application.ScreenUpdating = True

    ResetHolidays
    RepaintRoster
    RefreshGanttIfDrawn
    AddHolidayAt = True
    Exit Function
EH:
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    MsgBox "Не удалось добавить праздник: " & Err.Description, vbExclamation, "Праздники"
End Function

Public Sub DeleteHoliday(Optional ByVal NoAsk As Boolean = False)
    On Error GoTo EH
    Dim ws As Worksheet, c As Range, r As Long, n As Long
    Dim del As Object
    Set ws = ShByName(SH_HOL)
    If ws Is Nothing Then Exit Sub
    If ActiveSheet.Name <> SH_HOL Then ws.Activate

    Set del = CreateObject("Scripting.Dictionary")
    For Each c In Selection.Cells
        If c.Row >= 4 And c.Column <= 2 Then del(c.Row) = True
    Next c
    n = del.Count
    If n = 0 Then
        MsgBox "Выделите строку с праздником (ячейки A и B) и нажмите «Удалить».", vbInformation, "Праздники"
        Exit Sub
    End If
    If Not NoAsk Then
        If MsgBox("Удалить выбранные праздники: " & n & "?", vbQuestion + vbYesNo, "Праздники") <> vbYes Then Exit Sub
    End If

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    For r = LastRowOf(ws, 1) To 4 Step -1
        If del.exists(r) Then ws.Rows(r).Delete
    Next r
    Application.EnableEvents = True
    Application.ScreenUpdating = True

    ResetHolidays
    RepaintRoster
    RefreshGanttIfDrawn
    Exit Sub
EH:
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    MsgBox "Не удалось удалить праздник: " & Err.Description, vbExclamation, "Праздники"
End Sub

' Кнопка «Добавить» на листе «Праздники»: форма с датой и названием
Public Sub AddHoliday()
    On Error GoTo EH
    frmHoliday.Show
    Exit Sub
EH:
    MsgBox "Не удалось открыть окно: " & Err.Description, vbExclamation, "Праздники"
End Sub

' ---------- перекраска «Графика» под смены и праздники ----------
Public Sub RepaintRoster()
    On Error GoTo EH
    Dim ws As Worksheet
    Dim prevEvents As Boolean, prevScreen As Boolean
    prevEvents = Application.EnableEvents
    prevScreen = Application.ScreenUpdating
    Set ws = ShByName(SH_ROSTER)
    If ws Is Nothing Then Exit Sub

    Dim hol As Object
    Set hol = HolidaysCache()

    Dim shifts() As ShiftRec, nSh As Long, shiftCol() As Long
    ReadShifts ShByName(SH_SHIFT), shifts, nSh

    Dim days As Long, c As Long, r As Long, last As Long
    Dim i As Long, dt As Date, code As String, colr As Long, idx As Long
    Dim dayCol As Long, dayOff As Boolean, firstDay As Long, lastDay As Long
    Dim act As Object, isActive As Boolean, baseName As String, empId As String
    days = HorizonDays()
    If days < 1 Then days = 1

    Set act = EmployeeActiveMap()

    Application.ScreenUpdating = False
    Application.EnableEvents = False

    firstDay = ROSTER_FIRST_DAY
    lastDay = ROSTER_FIRST_DAY + days - 1

    ' шапка: номер дня недели и дата
    For c = firstDay To lastDay
        If IsDate(ws.Cells(3, c).Value) Then
            dt = CDate(ws.Cells(3, c).Value)
            ws.Cells(2, c).Value = WeekdayShort(dt)
            With ws.Cells(3, c)
                .Font.Bold = True
                .Font.Size = 8
                If IsDayOff(dt, hol) Then
                    .Interior.Color = OffDayColor()
                    .Font.Color = RGB(131, 60, 11)
                    ws.Cells(2, c).Interior.Color = OffDayColor()
                    ws.Cells(2, c).Font.Color = RGB(131, 60, 11)
                Else
                    .Interior.Pattern = xlNone
                    .Font.Color = RGB(0, 0, 0)
                    ws.Cells(2, c).Interior.Pattern = xlNone
                    ws.Cells(2, c).Font.Color = RGB(127, 127, 127)
                End If
            End With
        End If
    Next c

    ' клетки сотрудников
    last = LastRowOf(ws, 2)
    If LastRowOf(ws, 1) > last Then last = LastRowOf(ws, 1)
    For r = 4 To last
        If HasVal(ws.Cells(r, 1).Value) Then
            empId = NormCode(CStr(ws.Cells(r, 1).Value))
            isActive = act.exists(empId)
            baseName = Trim$(CStr(ws.Cells(r, 2).Value))
            baseName = Replace(baseName, " (Н/А)", "", 1, -1, vbTextCompare)
            ws.Cells(r, 2).Value = baseName & IIf(isActive, "", " (Н/А)")
            code = Trim$(CStr(ws.Cells(r, 3).Value))
            PaintTeamCell ws.Cells(r, 3), code
            If Not isActive Then
                With ws.Range(ws.Cells(r, 1), ws.Cells(r, 4))
                    .Interior.Color = RGB(96, 96, 96)
                    .Font.Color = RGB(255, 255, 255)
                End With
                ws.Cells(r, 2).Font.Bold = True
            Else
                ws.Cells(r, 2).Font.Bold = False
                ws.Range(ws.Cells(r, 1), ws.Cells(r, 2)).Interior.Pattern = xlNone
                ws.Cells(r, 4).Interior.Pattern = xlNone
                ws.Range(ws.Cells(r, 1), ws.Cells(r, 4)).Font.Color = RGB(0, 0, 0)
            End If
            For c = firstDay To lastDay
                If IsDate(ws.Cells(3, c).Value) Then
                    dt = CDate(ws.Cells(3, c).Value)
                    dayOff = IsDayOff(dt, hol)
                    code = ShiftCodeFromCell(ws.Cells(r, c).Value)
                    If Not isActive Then
                        ws.Cells(r, c).Interior.Color = RGB(96, 96, 96)
                        ws.Cells(r, c).Font.Color = RGB(255, 255, 255)
                        GoTo NextRosterDay
                    End If
                    ' Сотрудника снова сделали активным: вернуть чёрный шрифт
                    ws.Cells(r, c).Font.Color = RGB(0, 0, 0)
                    colr = -1
                    For i = 1 To nSh
                        If shifts(i).code = code Then
                            colr = shifts(i).Color
                            Exit For
                        End If
                    Next i
                    If Len(code) = 0 Then
                        ' пусто: выходной — оранжевым, иначе белым
                        If dayOff Then
                            ws.Cells(r, c).Interior.Color = OffDayColor()
                        Else
                            ws.Cells(r, c).Interior.Pattern = xlNone
                        End If
                    ElseIf colr >= 0 Then
                        ' смена по графику — цвет смены
                        ws.Cells(r, c).Interior.Color = colr
                    Else
                        ' всё, кроме смен (В, Б, О, С и прочее):
                        ' выходной/праздник — фон выходного, будний день — серый
                        If dayOff Then
                            ws.Cells(r, c).Interior.Color = OffDayColor()
                        Else
                            ws.Cells(r, c).Interior.Color = RGB(242, 242, 242)
                        End If
                    End If
NextRosterDay:
                End If
            Next c
        End If
    Next r

    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    Exit Sub
EH:
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
End Sub

Public Sub GoProcesses()
    On Error Resume Next
    ShByName(SH_PROC).Activate
    On Error GoTo 0
End Sub

Public Sub GoGantt()
    On Error Resume Next
    ShByName(SH_GANTT).Activate
    On Error GoTo 0
End Sub

' Keeps the visible roster rolling from this month through the next two months.
Public Sub UpdatePlanningHorizon()
    On Error GoTo EH
    Dim ws As Worksheet, wsSet As Worksheet, wsHist As Worksheet
    Dim d0 As Date, dEnd As Date, days As Long, oldLastCol As Long, newLastCol As Long
    Dim lastRow As Long, r As Long, c As Long, dt As Date, empId As String, shiftCode As String
    Dim valuesByDate As Object, archived As Object, key As String, histLast As Long
    Dim wd As Variant, prevSheet As Object, prevCell As Range
    Dim changed As Boolean, v As Variant

    Set ws = ShByName(SH_ROSTER)
    Set wsSet = ShByName(SH_SET)
    If ws Is Nothing Or wsSet Is Nothing Then Exit Sub
    d0 = DateSerial(Year(Date), Month(Date), 1)
    dEnd = DateSerial(Year(d0), Month(d0) + 3, 1)
    days = DateDiff("d", d0, dEnd)
    newLastCol = ROSTER_FIRST_DAY + days - 1

    changed = True
    If IsDate(wsSet.Range("B3").Value) Then
        If CDate(wsSet.Range("B3").Value) = d0 And AsLng(wsSet.Range("B4").Value) = days Then changed = False
    End If
    If Not changed Then
        For c = ROSTER_FIRST_DAY To newLastCol
            If Not IsDate(ws.Cells(3, c).Value) Then changed = True: Exit For
            If CDate(ws.Cells(3, c).Value) <> d0 + c - ROSTER_FIRST_DAY Then changed = True: Exit For
        Next c
    End If

    wsSet.Range("B3").Value = d0
    wsSet.Range("B3").NumberFormat = "dd.mm.yyyy"
    wsSet.Range("B4").Value = days
    wsSet.Range("B5").Value = "30 мин"
    If Not changed Then
        EnsureRosterMonthHeaders ws, d0, days
        RepaintRoster
        Exit Sub
    End If

    Set valuesByDate = CreateObject("Scripting.Dictionary")
    Set archived = CreateObject("Scripting.Dictionary")
    Set wsHist = ShByName("История графика")
    If wsHist Is Nothing Then
        Set wsHist = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        wsHist.Name = "История графика"
        wsHist.Cells(1, 1).Value = "ID сотрудника"
        wsHist.Cells(1, 2).Value = "Дата"
        wsHist.Cells(1, 3).Value = "Смена"
        wsHist.Cells(1, 4).Value = "Цех на дату"
        wsHist.Range("A1:D1").Font.Bold = True
    End If

    histLast = LastRowOf(wsHist, 1)
    For r = 2 To histLast
        If HasVal(wsHist.Cells(r, 1).Value) And IsDate(wsHist.Cells(r, 2).Value) Then
            key = NormCode(CStr(wsHist.Cells(r, 1).Value)) & "|" & CStr(CLng(CDate(wsHist.Cells(r, 2).Value)))
            archived(key) = r
        End If
    Next r

    oldLastCol = ws.Cells(3, ws.Columns.Count).End(xlToLeft).Column
    If oldLastCol < ROSTER_FIRST_DAY Then oldLastCol = ROSTER_FIRST_DAY - 1
    lastRow = LastRowOf(ws, 1)
    If LastRowOf(ws, 2) > lastRow Then lastRow = LastRowOf(ws, 2)
    For c = ROSTER_FIRST_DAY To oldLastCol
        v = ws.Cells(3, c).Value
        If IsDate(v) Then
            dt = CDate(v)
            For r = 4 To lastRow
                empId = Trim$(CStr(ws.Cells(r, 1).Value))
                shiftCode = Trim$(CStr(ws.Cells(r, c).Value))
                If Len(empId) > 0 And Len(shiftCode) > 0 Then
                    key = NormCode(empId) & "|" & CStr(CLng(dt))
                    If dt < d0 Then
                        If Not archived.exists(key) Then
                            histLast = LastRowOf(wsHist, 1) + 1
                            If histLast < 2 Then histLast = 2
                            wsHist.Cells(histLast, 1).Value = empId
                            wsHist.Cells(histLast, 2).Value = dt
                            wsHist.Cells(histLast, 2).NumberFormat = "dd.mm.yyyy"
                            wsHist.Cells(histLast, 3).Value = shiftCode
                            wsHist.Cells(histLast, 4).Value = ws.Cells(r, ROSTER_SHOP_COL).Value
                            archived(key) = histLast
                        End If
                    ElseIf dt < dEnd Then
                        valuesByDate(key) = shiftCode
                    End If
                End If
            Next r
        End If
    Next c

    ' All dates that remain in the visible window are restored by employee/date,
    ' not by their previous column number.
    If oldLastCol >= ROSTER_FIRST_DAY Then
        ws.Range(ws.Cells(2, ROSTER_FIRST_DAY), ws.Cells(lastRow, oldLastCol)).ClearContents
    End If
    If newLastCol > oldLastCol Then
        ws.Range(ws.Cells(2, oldLastCol + 1), ws.Cells(lastRow, newLastCol)).ClearContents
    End If
    wd = Split("Пн,Вт,Ср,Чт,Пт,Сб,Вс", ",")
    For c = 0 To days - 1
        dt = d0 + c
        ws.Cells(2, ROSTER_FIRST_DAY + c).Value = wd(Weekday(dt, vbMonday) - 1)
        ws.Cells(3, ROSTER_FIRST_DAY + c).Value = dt
        ws.Cells(3, ROSTER_FIRST_DAY + c).NumberFormat = "dd.mm"
    Next c
    For r = 4 To lastRow
        empId = Trim$(CStr(ws.Cells(r, 1).Value))
        If Len(empId) > 0 Then
            For c = 0 To days - 1
                dt = d0 + c
                key = NormCode(empId) & "|" & CStr(CLng(dt))
                If valuesByDate.exists(key) Then ws.Cells(r, ROSTER_FIRST_DAY + c).Value = valuesByDate(key)
            Next c
        End If
    Next r
    EnsureRosterMonthHeaders ws, d0, days
    ws.Range(ws.Cells(1, ROSTER_FIRST_DAY), ws.Cells(lastRow, newLastCol)).Columns.ColumnWidth = 6.5
    RepaintRoster
    ScrollRosterToCurrentMonth
    Exit Sub
EH:
    MsgBox "Не удалось обновить горизонт графика смен: " & Err.Description & vbCrLf & _
           "Рабочие смены не следует удалять вручную; проверьте лист «История графика».", _
           vbExclamation, "Горизонт планирования"
End Sub

' Month labels above the date row without merging cells.
Private Sub EnsureRosterMonthHeaders(ByVal ws As Worksheet, ByVal d0 As Date, ByVal days As Long)
    Dim monthNames As Variant, c As Long, firstCol As Long, lastCol As Long
    Dim dt As Date, monthStart As Date, caption As String
    If ws Is Nothing Or days < 1 Then Exit Sub
    monthNames = Split("Январь,Февраль,Март,Апрель,Май,Июнь,Июль,Август,Сентябрь,Октябрь,Ноябрь,Декабрь", ",")
    ws.Range(ws.Cells(1, ROSTER_FIRST_DAY), ws.Cells(1, ROSTER_FIRST_DAY + days - 1)).ClearContents
    firstCol = ROSTER_FIRST_DAY
    monthStart = DateSerial(Year(d0), Month(d0), 1)
    For c = 1 To days + 1
        If c <= days Then
            dt = d0 + c - 1
        Else
            dt = DateSerial(Year(d0), Month(d0) + 3, 1)
        End If
        If c > days Or Month(dt) <> Month(monthStart) Or Year(dt) <> Year(monthStart) Then
            lastCol = ROSTER_FIRST_DAY + c - 2
            caption = CStr(monthNames(Month(monthStart) - 1)) & " " & CStr(Year(monthStart))
            With ws.Range(ws.Cells(1, firstCol), ws.Cells(1, lastCol))
                .MergeCells = False
                .HorizontalAlignment = xlCenterAcrossSelection
                .VerticalAlignment = xlCenter
                .Font.Bold = True
                .Font.Color = RGB(31, 78, 121)
            End With
            ws.Cells(1, firstCol).Value = caption
            If c <= days Then
                firstCol = ROSTER_FIRST_DAY + c - 1
                monthStart = DateSerial(Year(dt), Month(dt), 1)
            End If
        End If
    Next c
    ws.Rows(1).RowHeight = 18
End Sub

Private Function WeekdayShort(ByVal dt As Date) As String
    Dim wd As Variant
    wd = Split("Пн,Вт,Ср,Чт,Пт,Сб,Вс", ",")
    WeekdayShort = CStr(wd(Weekday(dt, vbMonday) - 1))
End Function

Public Sub ScrollRosterToCurrentMonth()
    On Error GoTo EH
    Dim ws As Worksheet
    Set ws = ShByName(SH_ROSTER)
    If ws Is Nothing Then Exit Sub
    ws.Activate
    ActiveWindow.FreezePanes = False
    ws.Cells(4, ROSTER_FIRST_DAY).Select
    ActiveWindow.FreezePanes = True
    Application.GoTo ws.Cells(4, ROSTER_FIRST_DAY), True
    Exit Sub
EH:
End Sub

' Завершённые процессы: серая подсветка всей строки, КРОМЕ ячейки «Цвет» (L):
' цвет процесса остаётся оригинальным. Поэтому правило ставится на два диапазона: A:K и M:W.
Public Sub HighlightCompletedProcesses()
    On Error GoTo EH
    Dim ws As Worksheet, last As Long, sep As String
    Dim rngA As Range, rngB As Range, rngL As Range
    Set ws = ShByName(SH_PROC)
    If ws Is Nothing Then Exit Sub
    last = LastProcRow(ws)
    If last < 4 Then Exit Sub
    sep = Application.International(xlListSeparator)
    Set rngA = ws.Range("A4:K" & last)
    Set rngB = ws.Range("M4:W" & last)
    Set rngL = ws.Range("L4:L" & last)

    If CompletedRuleReady(rngA) Then
        If CompletedRuleReady(rngB) Then
            If rngL.FormatConditions.Count = 0 Then Exit Sub
        End If
    End If

    ' старые правила могли покрывать A:W целиком — снимаем весь набор
    ws.Range("A4:W" & last).FormatConditions.Delete
    ApplyCompletedRule rngA, sep
    ApplyCompletedRule rngB, sep
    Exit Sub
EH:
    ' Формат — не критичная часть: молча выходим.
End Sub

' В диапазоне уже стоит наше правило подсветки завершённых?
Private Function CompletedRuleReady(ByVal rng As Range) As Boolean
    Dim f As String
    If rng.FormatConditions.Count <> 1 Then Exit Function
    On Error Resume Next
    f = CStr(rng.FormatConditions(1).Formula1)
    On Error GoTo 0
    If InStr(1, f, "$W4", vbTextCompare) = 0 Then Exit Function
    If StrComp(rng.FormatConditions(1).AppliesTo.Address, rng.Address, vbTextCompare) <> 0 Then Exit Function
    If rng.FormatConditions(1).Interior.Color <> RGB(230, 230, 230) Then Exit Function
    If rng.FormatConditions(1).Font.Color <> RGB(100, 100, 100) Then Exit Function
    CompletedRuleReady = True
End Function

' Ставит одно правило подсветки на указанный диапазон.
Private Sub ApplyCompletedRule(ByVal rng As Range, ByVal sep As String)
    Dim fc As FormatCondition
    ' Русские имена функций: иначе Excel перепишет формулу на _xludf и файл испортится.
    On Error Resume Next
    Set fc = rng.FormatConditions.Add(Type:=xlExpression, Formula1:= _
         "=ИЛИ($W4=1" & sep & "И(ЕЧИСЛО($H4)" & sep & "ЕЧИСЛО($O4)" & sep & _
         "$H4<ТДАТА()-1" & sep & "$O4<ТДАТА()-1))")
    On Error GoTo 0
    If fc Is Nothing Then
        ' запасной вариант для Excel с английским интерфейсом
        On Error Resume Next
        Set fc = rng.FormatConditions.Add(Type:=xlExpression, Formula1:= _
             "=OR($W4=1" & sep & "AND(ISNUMBER($H4)" & sep & "ISNUMBER($O4)" & sep & _
             "$H4<NOW()-1" & sep & "$O4<NOW()-1))")
        On Error GoTo 0
    End If
    If Not fc Is Nothing Then
        fc.Interior.Color = RGB(230, 230, 230)
        fc.Font.Color = RGB(100, 100, 100)
    End If
End Sub

' ---------- контекстные действия диаграммы Ганта ----------

Private Function GanttMacroRef(ByVal procName As String) As String
    GanttMacroRef = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!" & procName
End Function

Private Sub DeletePopupIfExists(ByVal barName As String)
    On Error Resume Next
    Application.CommandBars(barName).Delete
    On Error GoTo 0
End Sub

Private Sub AddPopupButton(ByVal bar As Object, ByVal caption As String, _
        ByVal procName As String, Optional ByVal tagValue As String = "")
    Dim btn As Object
    Set btn = bar.Controls.Add(1)
    btn.Caption = caption
    btn.OnAction = GanttMacroRef(procName)
    If Len(tagValue) > 0 Then btn.Tag = tagValue
End Sub

Private Function GanttProcessCaption(ByVal ws As Worksheet, ByVal r As Long) As String
    Dim id As String, ord As String, prod As String
    id = Trim$(CStr(ws.Cells(r, 1).Value))
    ord = Trim$(CStr(ws.Cells(r, 2).Value))
    prod = Trim$(CStr(ws.Cells(r, 5).Value))
    If Len(id) = 0 Then id = "стр. " & r
    GanttProcessCaption = id
    If Len(ord) > 0 Then GanttProcessCaption = GanttProcessCaption & " / заказ " & ord
    If Len(prod) > 0 Then GanttProcessCaption = GanttProcessCaption & " / " & prod
End Function

Public Function GanttRowsAtSlot(ByVal lineCode As String, ByVal slotStart As Date) As Collection
    Dim result As New Collection
    Dim ws As Worksheet, r As Long, last As Long, st As Date, en As Date
    Dim setupBefore As Double, setupAfter As Double, prodMin As Double
    Dim slotEnd As Date, d0 As Date, horizonEnd As Date
    Dim pr As ProdRec, lr As LineRec, speed As Double, streams As Double, qty As Double
    Dim status As String

    Set ws = ShByName(SH_PROC)
    If ws Is Nothing Then Set GanttRowsAtSlot = result: Exit Function
    slotEnd = CDate(CDbl(slotStart) + StepMinutes() / 1440#)
    d0 = HorizonStart()
    horizonEnd = CDate(CDbl(d0) + HorizonDays())
    last = LastProcRow(ws)

    For r = 4 To last
        If HasVal(ws.Cells(r, 4).Value) And NormCode(CStr(ws.Cells(r, 4).Value)) = NormCode(lineCode) Then
            If IsDate(ws.Cells(r, 8).Value) Then
                st = CDate(ws.Cells(r, 8).Value)
                setupBefore = AsDbl(ws.Cells(r, 18).Value)
                setupAfter = AsDbl(ws.Cells(r, 19).Value)
                prodMin = AsDbl(ws.Cells(r, 14).Value) * 60#
                If prodMin <= 0 Then
                    pr = GetProduct(CStr(ws.Cells(r, 5).Value))
                    lr = GetLine(CStr(ws.Cells(r, 4).Value))
                    qty = AsDbl(ws.Cells(r, 6).Value)
                    speed = AsDbl(ws.Cells(r, 10).Value): If speed <= 0 Then speed = pr.speed
                    streams = AsDbl(ws.Cells(r, 11).Value): If streams <= 0 Then streams = pr.streams
                    If speed <= 0 Then speed = lr.speed
                    If streams <= 0 Then streams = lr.streams
                    prodMin = CalcProcDur(qty, speed, streams)
                End If
                If prodMin > 0 Then
                    setupBefore = RoundUpTo(setupBefore, StepMinutes())
                    setupAfter = RoundUpTo(setupAfter, StepMinutes())
                    en = CDate(CDbl(st) + (setupBefore + prodMin + setupAfter) / 1440#)
                    status = NormCode(CStr(ws.Cells(r, 16).Value))
                    If st < slotEnd And slotStart < en Then
                        If st < horizonEnd And en > CDate(CDbl(d0) - 32#) Then result.Add r
                    End If
                End If
            End If
        End If
    Next r
    Set GanttRowsAtSlot = result
End Function

Public Sub ShowGanttContextMenu(ByVal Target As Range)
    On Error GoTo EH
    Dim wsG As Worksheet, wsP As Worksheet, rowIdx As Long, colIdx As Long
    Dim lineCode As String, d0 As Date, visibleStart As Date, slotStart As Date
    Dim rows As Collection, bar As Object, i As Long, r As Long, cap As String
    Set wsG = ShByName(SH_GANTT)
    Set wsP = ShByName(SH_PROC)
    If wsG Is Nothing Or wsP Is Nothing Or Target Is Nothing Then Exit Sub

    rowIdx = Target.Cells(1, 1).Row
    colIdx = Target.Cells(1, 1).Column
    If rowIdx < 7 Or colIdx < 4 Then Exit Sub
    lineCode = Trim$(CStr(wsG.Cells(rowIdx, 1).Value))
    If Len(lineCode) = 0 Then Exit Sub

    d0 = HorizonStart()
    visibleStart = DateSerial(Year(d0), Month(d0) - 1, 1)
    slotStart = CDate(CDbl(visibleStart) + (colIdx - 4) * StepMinutes() / 1440#)
    Set rows = GanttRowsAtSlot(lineCode, slotStart)
    gGanttContextRow = rowIdx
    gGanttContextCol = colIdx
    gGanttLineCode = lineCode
    gGanttStart = slotStart
    gGanttProcessRow = 0

    If rows.Count = 0 Then
        DeletePopupIfExists "GanttEmptyPopup"
        Set bar = Application.CommandBars.Add(Name:="GanttEmptyPopup", Position:=5, Temporary:=True)
        AddPopupButton bar, "Создать", "CreateProcFromGanttCell"
        AddPopupButton bar, "Ремонт линии", "CreateRepairFromGanttCell"
        AddPopupButton bar, "Отмена", "CancelGanttContext"
        bar.ShowPopup
        Exit Sub
    End If

    If rows.Count = 1 Then
        gGanttProcessRow = CLng(rows(1))
        ShowGanttProcessActions
        Exit Sub
    End If

    DeletePopupIfExists "GanttPickPopup"
    Set bar = Application.CommandBars.Add(Name:="GanttPickPopup", Position:=5, Temporary:=True)
    For i = 1 To rows.Count
        r = CLng(rows(i))
        cap = GanttProcessCaption(wsP, r)
        AddPopupButton bar, cap, "ChooseGanttProcess", CStr(r)
    Next i
    AddPopupButton bar, "Отмена", "CancelGanttContext"
    bar.ShowPopup
    Exit Sub
EH:
    MsgBox "Не удалось открыть меню Ганта: " & Err.Description, vbExclamation, "Гант"
End Sub

Public Sub ChooseGanttProcess()
    On Error GoTo EH
    Dim tagValue As String
    tagValue = CStr(Application.CommandBars.ActionControl.Tag)
    If Not IsNumeric(tagValue) Then Exit Sub
    gGanttProcessRow = CLng(tagValue)
    ShowGanttProcessActions
    Exit Sub
EH:
    MsgBox "Не удалось выбрать процесс: " & Err.Description, vbExclamation, "Гант"
End Sub

Private Sub ShowGanttProcessActions()
    Dim bar As Object, ws As Worksheet, caption As String
    Set ws = ShByName(SH_PROC)
    If ws Is Nothing Or gGanttProcessRow < 4 Then Exit Sub
    caption = GanttProcessCaption(ws, gGanttProcessRow)
    If IsRepairRow(ws, gGanttProcessRow) Then
        caption = "ремонт на линии " & Trim$(CStr(ws.Cells(gGanttProcessRow, 4).Value))
    End If
    DeletePopupIfExists "GanttProcessPopup"
    Set bar = Application.CommandBars.Add(Name:="GanttProcessPopup", Position:=5, Temporary:=True)
    AddPopupButton bar, "Показать в процессах", "ShowProcInList"
    AddPopupButton bar, "Удалить — " & caption, "DeleteProcFromGantt"
    AddPopupButton bar, "Изменить — " & caption, "EditProcFromGantt"
    AddPopupButton bar, "Отмена", "CancelGanttContext"
    bar.ShowPopup
End Sub

Public Sub DeleteProcFromGantt()
    On Error GoTo EH
    Dim ws As Worksheet, r As Long, caption As String
    Set ws = ShByName(SH_PROC)
    r = gGanttProcessRow
    If ws Is Nothing Or r < 4 Then Exit Sub
    caption = GanttProcessCaption(ws, r)
    If IsProcessLockedByCompletion(ws, r) Then
        MsgBox "Завершённый процесс нельзя удалить.", vbInformation, "Гант"
        Exit Sub
    End If
    If MsgBox("Удалить процесс " & caption & "?", vbQuestion + vbYesNo, "Подтверждение удаления") <> vbYes Then Exit Sub
    ws.Rows(r).Delete
    gGanttProcessRow = 0
    RunAll
    Exit Sub
EH:
    MsgBox "Не удалось удалить процесс с Ганта: " & Err.Description, vbExclamation, "Гант"
End Sub

Public Sub EditProcFromGantt()
    On Error GoTo EH
    If gGanttProcessRow < 4 Then Exit Sub
    If IsRepairRow(ShByName(SH_PROC), gGanttProcessRow) Then
        EditRepairFromGantt
        Exit Sub
    End If
    gProcEditRow = gGanttProcessRow
    gProcCommentOnly = IsProcessLockedByCompletion(ShByName(SH_PROC), gGanttProcessRow, False)
    gProcPresetLine = ""
    gProcPresetStart = 0
    gProcPresetAuto = True
    ShByName(SH_PROC).Activate
    frmProc.Show
    Exit Sub
EH:
    MsgBox "Не удалось открыть процесс с Ганта: " & Err.Description, vbExclamation, "Гант"
End Sub

Public Sub CreateProcFromGanttCell()
    On Error GoTo EH
    If Len(Trim$(gGanttLineCode)) = 0 Or gGanttStart = 0 Then Exit Sub
    gProcEditRow = 0
    gProcCommentOnly = False
    gProdPresetView = "": gProdPresetMark = "": gProdPresetKind = ""
    gProdPresetWidth = "": gProdPresetThick = ""
    gProcPresetLine = gGanttLineCode
    gProcPresetStart = gGanttStart
    gProcPresetAuto = True
    ShByName(SH_PROC).Activate
    frmProc.Show
    Exit Sub
EH:
    MsgBox "Не удалось создать процесс из Ганта: " & Err.Description, vbExclamation, "Гант"
End Sub

Public Sub CreateRepairFromGanttCell()
    On Error GoTo EH
    ShowRepairForm 0
    Exit Sub
EH:
    MsgBox "Не удалось создать ремонт: " & Err.Description, vbExclamation, "Ремонт"
End Sub

Public Sub EditRepairFromGantt()
    On Error GoTo EH
    If gGanttProcessRow < 4 Then Exit Sub
    ShowRepairForm gGanttProcessRow
    Exit Sub
EH:
    MsgBox "Не удалось изменить ремонт: " & Err.Description, vbExclamation, "Ремонт"
End Sub

' Общая форма ремонта: 0 — новый ремонт, иначе номер строки листа «Процессы»
Public Sub ShowRepairForm(ByVal editRow As Long)
    On Error GoTo EH
    gRepairEditRow = editRow
    ShByName(SH_PROC).Activate
    frmRepair.Show
    Exit Sub
EH:
    MsgBox "Не удалось открыть форму ремонта: " & Err.Description, vbExclamation, "Ремонт"
End Sub

' Переход с полосы Ганта на строку процесса в списке
Public Sub ShowProcInList()
    On Error GoTo EH
    Dim ws As Worksheet, r As Long
    r = gGanttProcessRow
    If r < 4 Then Exit Sub
    Set ws = ShByName(SH_PROC)
    If ws Is Nothing Then Exit Sub
    ws.Activate
    Application.GoTo ws.Cells(r, 1), True
    Exit Sub
EH:
    MsgBox "Не удалось показать процесс в списке: " & Err.Description, vbExclamation, "Процессы"
End Sub

' Сохраняет ремонт и пересчитывает план. Возвращает True при успехе.
Public Function SaveRepair(ByVal editRow As Long, ByVal lineCode As String, _
        ByVal dt As Date, ByVal durMin As Long, ByVal note As String) As Boolean
    On Error GoTo EH
    Dim ws As Worksheet, r As Long, last As Long
    Set ws = ShByName(SH_PROC)
    If ws Is Nothing Then Exit Function
    lineCode = Trim$(lineCode)
    If Len(lineCode) = 0 Then Exit Function
    If Not LineExists(lineCode) Then
        MsgBox "Линия <" & lineCode & "> не найдена в справочнике.", vbExclamation, "Ремонт"
        Exit Function
    End If
    If durMin < StepMinutes() Then durMin = StepMinutes()

    r = editRow
    If r < 4 Then
        last = LastProcRow(ws)
        r = last + 1
        If r < 4 Then r = 4
        ws.Cells(r, 1).Value = NextProcId(ws, last)
    End If

    Application.EnableEvents = False
    ws.Cells(r, 4).Value = lineCode
    ws.Cells(r, 8).Value = dt
    ws.Cells(r, 8).NumberFormat = "dd.mm.yyyy hh:mm"
    ws.Cells(r, 13).Value = note
    ws.Cells(r, 21).Value = "Ремонт"
    ws.Cells(r, 22).Value = durMin
    ws.Cells(r, 22).NumberFormat = "0"
    Application.EnableEvents = True

    EnsureRepairColor r
    gGanttLineCode = ""
    gGanttStart = 0
    RunAll
    SaveRepair = True
    Exit Function
EH:
    Application.EnableEvents = True
    MsgBox "Ошибка ремонта: " & Err.Description, vbExclamation, "Ремонт"
End Function


' Ремонт линии: пошаговый ввод без формы (0 = новый ремонт, иначе номер строки)
Public Sub RepairWizard(ByVal editRow As Long)
    On Error GoTo EH
    Dim ws As Worksheet, r As Long, last As Long
    Dim lineCode As String, s As String, raw As String
    Dim dt As Date, dur As Long, note As String

    Set ws = ShByName(SH_PROC)
    If ws Is Nothing Then Exit Sub

    If editRow >= 4 Then
        r = editRow
        lineCode = Trim$(CStr(ws.Cells(r, 4).Value))
        If IsDate(ws.Cells(r, 8).Value) Then dt = CDate(ws.Cells(r, 8).Value)
        dur = AsLng(ws.Cells(r, 22).Value)
        note = Trim$(CStr(ws.Cells(r, 13).Value))
        If IsProcessLockedByCompletion(ws, r) Then
            s = InputBox("Ремонт завершён: можно менять только примечание." & vbCrLf & _
                         "Линия: " & lineCode & vbCrLf & vbCrLf & "Новое примечание:", _
                         "Ремонт " & lineCode, note)
            If StrPtr(s) = 0 Then Exit Sub
            ws.Cells(r, 13).Value = Trim$(s)
            RunAll
            Exit Sub
        End If
    Else
        r = 0
        lineCode = Trim$(gGanttLineCode)
        dt = gGanttStart
        If dt = 0 Then dt = CDate(Int(Now) + TimeSerial(Hour(Now), 0, 0))
        dur = StepMinutes()
        note = ""
    End If

    s = InputBox("Код линии (например " & FirstLineCode() & "):", "Ремонт — линия", lineCode)
    If StrPtr(s) = 0 Then Exit Sub
    lineCode = Trim$(s)
    If Len(lineCode) = 0 Then Exit Sub
    If Not LineExists(lineCode) Then
        MsgBox "Линия «" & lineCode & "» не найдена в справочнике.", vbExclamation, "Ремонт"
        Exit Sub
    End If

    s = InputBox("Начало (дд.мм.гггг чч:мм):", "Ремонт — начало", Format$(dt, "dd.mm.yyyy hh:nn"))
    If StrPtr(s) = 0 Then Exit Sub
    If Not IsDate(s) Then
        MsgBox "Не удалось разобрать дату и время.", vbExclamation, "Ремонт"
        Exit Sub
    End If
    dt = CDate(s)

    s = InputBox("Длительность ремонта, мин (шаг " & StepMinutes() & "):", _
                 "Ремонт — длительность", CStr(dur))
    If StrPtr(s) = 0 Then Exit Sub
    raw = Replace(Trim$(s), ",", ".")
    If Not IsNumeric(raw) Then
        MsgBox "Длительность — это число минут.", vbExclamation, "Ремонт"
        Exit Sub
    End If
    dur = CLng(RoundUpTo(CDbl(raw), StepMinutes()))
    If dur < StepMinutes() Then
        MsgBox "Минимальная длительность — " & StepMinutes() & " мин.", vbExclamation, "Ремонт"
        Exit Sub
    End If

    s = InputBox("Примечание (можно оставить пустым):", "Ремонт — примечание", note)
    If StrPtr(s) = 0 Then Exit Sub
    note = Trim$(s)

    If r < 4 Then
        last = LastProcRow(ws)
        r = last + 1
        If r < 4 Then r = 4
        ws.Cells(r, 1).Value = NextProcId(ws, last)
    End If

    Application.EnableEvents = False
    ws.Cells(r, 4).Value = lineCode
    ws.Cells(r, 8).Value = dt
    ws.Cells(r, 8).NumberFormat = "dd.mm.yyyy hh:mm"
    ws.Cells(r, 13).Value = note
    ws.Cells(r, 21).Value = "РЕМОНТ"
    ws.Cells(r, 22).Value = dur
    ws.Cells(r, 22).NumberFormat = "0"
    Application.EnableEvents = True

    gGanttLineCode = ""
    gGanttStart = 0
    RunAll
    Exit Sub
EH:
    Application.EnableEvents = True
    MsgBox "Ошибка ремонта: " & Err.Description, vbExclamation, "Ремонт"
End Sub

Private Function LineExists(ByVal code As String) As Boolean
    Dim ws As Worksheet, r As Long, last As Long
    Set ws = ShByName(SH_LINES)
    If ws Is Nothing Then Exit Function
    last = LastRowOf(ws, 1)
    For r = 4 To last
        If NormCode(CStr(ws.Cells(r, 1).Value)) = NormCode(code) Then
            LineExists = True
            Exit Function
        End If
    Next r
End Function

Private Function FirstLineCode() As String
    Dim ws As Worksheet, r As Long, last As Long
    Set ws = ShByName(SH_LINES)
    If ws Is Nothing Then Exit Function
    last = LastRowOf(ws, 1)
    For r = 4 To last
        If Len(Trim$(CStr(ws.Cells(r, 1).Value))) > 0 Then
            If NormCode(CStr(ws.Cells(r, 8).Value)) <> "НЕТ" Then
                FirstLineCode = Trim$(CStr(ws.Cells(r, 1).Value))
                Exit Function
            End If
        End If
    Next r
End Function

Public Sub CancelGanttContext()
    gGanttProcessRow = 0
End Sub




' Сортировка по номеру ID процесса (числовой хвост, затем сам текст).
Public Sub SortProcById()
    On Error GoTo EH
    Dim ws As Worksheet, last As Long, r As Long, n As Long, i As Long, j As Long
    Dim rows() As Long, keys() As Long, txts() As String, tmp As Long, tk As Long, ts As String
    Dim stColor() As Long, stFont() As Long, stFill() As Boolean
    Dim tkC As Long, tkF As Long, tkFll As Boolean
    Set ws = ShByName(SH_PROC)
    If ws Is Nothing Then Exit Sub
    If ActiveSheet.Name <> SH_PROC Then ws.Activate
    last = LastProcRow(ws)
    If last < 4 Then Exit Sub

    n = 0
    ReDim rows(1 To last - 3)
    ReDim keys(1 To last - 3)
    ReDim txts(1 To last - 3)
    ReDim stColor(1 To last - 3)
    ReDim stFont(1 To last - 3)
    ReDim stFill(1 To last - 3)
    For r = 4 To last
        If HasVal(ws.Cells(r, 4).Value) Or HasVal(ws.Cells(r, 5).Value) Then
            n = n + 1
            rows(n) = r
            txts(n) = Trim$(CStr(ws.Cells(r, 1).Value))
            keys(n) = CLng(TrailingNumber(txts(n)))
            stColor(n) = ws.Cells(r, 16).Interior.Color
            stFont(n) = ws.Cells(r, 16).Font.Color
            stFill(n) = (ws.Cells(r, 16).Interior.Pattern <> xlNone)
        End If
    Next r
    If n < 2 Then Exit Sub

    ' сортировка вставками: по числу в ID, при равенстве — по тексту ID
    For i = 2 To n
        tmp = rows(i)
        tk = keys(i)
        ts = txts(i)
        tkC = stColor(i)
        tkF = stFont(i)
        tkFll = stFill(i)
        j = i - 1
        Do While j >= 1
            If keys(j) > tk Or (keys(j) = tk And StrComp(txts(j), ts, vbTextCompare) > 0) Then
                rows(j + 1) = rows(j)
                keys(j + 1) = keys(j)
                txts(j + 1) = txts(j)
                stColor(j + 1) = stColor(j)
                stFont(j + 1) = stFont(j)
                stFill(j + 1) = stFill(j)
                j = j - 1
            Else
                Exit Do
            End If
        Loop
        rows(j + 1) = tmp
        keys(j + 1) = tk
        txts(j + 1) = ts
        stColor(j + 1) = tkC
        stFont(j + 1) = tkF
        stFill(j + 1) = tkFll
    Next i

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Dim buf As Variant, outArr As Variant
    ReDim buf(1 To n, 1 To 23)
    ReDim outArr(1 To n, 1 To 23)
    For i = 1 To n
        buf = ws.Range(ws.Cells(rows(i), 1), ws.Cells(rows(i), 23)).Value
        For j = 1 To 23
            outArr(i, j) = buf(1, j)
        Next j
    Next i
    ws.Range(ws.Cells(4, 1), ws.Cells(3 + n, 23)).Value = outArr
    If 4 + n <= last Then
        ws.Range(ws.Cells(4 + n, 1), ws.Cells(last, 23)).ClearContents
        ws.Range(ws.Cells(4 + n, 16), ws.Cells(last, 16)).Interior.Pattern = xlNone
        ws.Range(ws.Cells(4 + n, 12), ws.Cells(last, 12)).Interior.Pattern = xlNone
    End If
    ' фон «Статуса» переезжает вместе со своей строкой
    For i = 1 To n
        With ws.Cells(3 + i, 16)
            If stFill(i) Then
                .Interior.Color = stColor(i)
            Else
                .Interior.Pattern = xlNone
            End If
            .Font.Color = stFont(i)
        End With
    Next i
    ' ячейка «Цвет» тоже переезжает: красим по индексу палитры из строки
    RepaintProcColors ws, 4, 3 + n
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    ws.Cells(4, 1).Select
    Exit Sub
EH:
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    MsgBox "Не удалось отсортировать по ID: " & Err.Description, vbExclamation, "Процессы"
End Sub


' ---------- меню по правому клику на строке списка «Процессы» ----------


Public Sub ShowProcListMenu(ByVal Target As Range)
    On Error GoTo EH
    Dim ws As Worksheet, bar As Object, r As Long, cap As String
    Set ws = ShByName(SH_PROC)
    If ws Is Nothing Or Target Is Nothing Then Exit Sub
    r = Target.Cells(1, 1).Row
    If r < 4 Then Exit Sub
    If Not HasVal(ws.Cells(r, 4).Value) Then Exit Sub
    gProcListRow = r
    cap = GanttProcessCaption(ws, r)
    If IsRepairRow(ws, r) Then
        cap = "Ремонт на линии " & Trim$(CStr(ws.Cells(r, 4).Value))
    End If
    DeletePopupIfExists "ProcListPopup"
    Set bar = Application.CommandBars.Add(Name:="ProcListPopup", Position:=5, Temporary:=True)
    AddPopupButton bar, "Показать в Ганте", "ShowProcInGantt"
    AddPopupButton bar, "Удалить — " & cap, "DeleteProcFromList"
    AddPopupButton bar, "Изменить — " & cap, "EditProcFromList"
    AddPopupButton bar, "Отмена", "CancelProcListContext"
    bar.ShowPopup
    Exit Sub
EH:
    MsgBox "Не удалось открыть меню: " & Err.Description, vbExclamation, "Процессы"
End Sub

' Номер строки Ганта для линии; 0 — линия на диаграмме не найдена.
Private Function FindGanttRow(ByVal wsG As Worksheet, ByVal lineCode As String) As Long
    Dim r As Long, last As Long
    last = LastRowOf(wsG, 1)
    For r = 7 To last
        If NormCode(CStr(wsG.Cells(r, 1).Value)) = NormCode(lineCode) Then
            FindGanttRow = r
            Exit Function
        End If
    Next r
End Function

' Переход на Гант к полосе выбранного процесса.
Public Sub ShowProcInGantt()
    On Error GoTo EH
    Dim ws As Worksheet, wsG As Worksheet, r As Long, gRow As Long, col As Long
    Dim d0 As Date, visibleStart As Date, stepMin As Long, startDt As Date
    r = gProcListRow
    If r < 4 Then Exit Sub
    Set ws = ShByName(SH_PROC)
    Set wsG = ShByName(SH_GANTT)
    If ws Is Nothing Or wsG Is Nothing Then Exit Sub
    If Not IsDate(ws.Cells(r, 8).Value) Then
        MsgBox "У процесса нет даты начала — показать на Ганте нельзя.", vbInformation, "Процессы"
        Exit Sub
    End If
    startDt = CDate(ws.Cells(r, 8).Value)
    gRow = FindGanttRow(wsG, CStr(ws.Cells(r, 4).Value))
    If gRow = 0 Then
        MsgBox "Линии <" & Trim$(CStr(ws.Cells(r, 4).Value)) & "> нет на диаграмме.", vbInformation, "Процессы"
        Exit Sub
    End If
    d0 = HorizonStart()
    visibleStart = DateSerial(Year(d0), Month(d0) - 1, 1)
    stepMin = StepMinutes()
    If stepMin < 1 Then stepMin = 30
    col = 4 + CLng(Int((CDbl(startDt) - CDbl(visibleStart)) * 1440# / stepMin))
    If col < 4 Then col = 4
    wsG.Activate
    Application.GoTo wsG.Cells(gRow, col), True
    Exit Sub
EH:
    MsgBox "Не удалось показать процесс на Ганте: " & Err.Description, vbExclamation, "Процессы"
End Sub

' Изменение из меню списка: ремонт — форма ремонта, процесс — форма процесса.
Public Sub EditProcFromList()
    On Error GoTo EH
    Dim ws As Worksheet, r As Long
    r = gProcListRow
    Set ws = ShByName(SH_PROC)
    If ws Is Nothing Or r < 4 Then Exit Sub
    ws.Activate
    ws.Cells(r, 1).Select
    EditProc
    Exit Sub
EH:
    MsgBox "Не удалось изменить строку: " & Err.Description, vbExclamation, "Процессы"
End Sub

' Удаление из меню списка — та же проверка, что и у кнопки «Удалить».
Public Sub DeleteProcFromList()
    On Error GoTo EH
    Dim ws As Worksheet, r As Long
    r = gProcListRow
    Set ws = ShByName(SH_PROC)
    If ws Is Nothing Or r < 4 Then Exit Sub
    ws.Activate
    ws.Cells(r, 1).Select
    DeleteProc
    Exit Sub
EH:
    MsgBox "Не удалось удалить строку: " & Err.Description, vbExclamation, "Процессы"
End Sub

Public Sub CancelProcListContext()
    gProcListRow = 0
End Sub

' Кнопка «Ремонт» в шапке: новый ремонт, линия подставлена из выделенной строки.
Public Sub NewRepairProc()
    On Error GoTo EH
    Dim ws As Worksheet, r As Long
    Set ws = ShByName(SH_PROC)
    If ws Is Nothing Then Exit Sub
    ws.Activate
    r = Selection.Cells(1, 1).Row
    gGanttStart = 0
    gGanttLineCode = ""
    If r >= 4 Then gGanttLineCode = Trim$(CStr(ws.Cells(r, 4).Value))
    ShowRepairForm 0
    Exit Sub
EH:
    MsgBox "Не удалось создать ремонт: " & Err.Description, vbExclamation, "Ремонт"
End Sub

' Перекраска ячеек «Цвет» после перестановки строк: индекс палитры уже переехал
' вместе со строкой, по нему и красим. Ремонт красится своим узором.
Private Sub RepaintProcColors(ByVal ws As Worksheet, ByVal firstRow As Long, ByVal lastRow As Long)
    Dim r As Long
    For r = firstRow To lastRow
        If IsRepairRow(ws, r) Then
            EnsureRepairColor r
        Else
            EnsureProcColor r
        End If
    Next r
End Sub
' Разово правит подпись кнопки «Ремонт» в шапке листа «Процессы».
' Нужна потому, что из PowerShell текст фигуры не выставляется.
Public Sub FixRepairButtonCaption()
    On Error Resume Next
    Dim ws As Worksheet, sh As Shape
    Set ws = ShByName(SH_PROC)
    If ws Is Nothing Then Exit Sub
    For Each sh In ws.Shapes
        If sh.OnAction = "NewRepairProc" Then
            sh.TextFrame.Characters.Text = "Ремонт"
            sh.TextFrame.Characters.Font.Size = 9
            sh.TextFrame.Characters.Font.Name = "Calibri"
        End If
    Next sh
    On Error GoTo 0
End Sub

' Разово правит подписи кнопок: расчёт и внешняя база.
Public Sub FixAllButtonCaptions()
    On Error Resume Next
    Dim ws As Worksheet, sh As Shape, cap As String
    For Each ws In ThisWorkbook.Worksheets
        For Each sh In ws.Shapes
            cap = ""
            Select Case sh.OnAction
                Case "RunAll": cap = "Пересчитать и построить"
                Case "ShowDbSettings": cap = "Настройки внешней БД"
                Case "RefreshStockFromDb": cap = "Обновить из внешней БД"
            End Select
            If Len(cap) > 0 Then
                sh.TextFrame.Characters.Text = cap
                sh.TextFrame.Characters.Font.Size = 9
                sh.TextFrame.Characters.Font.Name = "Calibri"
            End If
        Next sh
    Next ws
    On Error GoTo 0
End Sub