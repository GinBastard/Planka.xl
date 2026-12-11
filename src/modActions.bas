Option Explicit

Public Sub RunAll()
    On Error GoTo EH
    Application.ScreenUpdating = False
    Application.EnableEvents = False

    If Compute() Then
        DrawGantt
    End If

    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Exit Sub

EH:
    Application.EnableEvents = True
    Application.ScreenUpdating = True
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
        .Value = "Нажмите «Пересчитать и нарисовать» на листе «Процессы»"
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
    frmProc.Show
    Exit Sub
EH:
    MsgBox "Не удалось открыть форму процесса: " & Err.Description, vbExclamation, "Процесс"
End Sub

' Изменить процесс в строке, где стоит курсор
Public Sub EditProc()
    On Error GoTo EH
    Dim ws As Worksheet, r As Long
    Set ws = ShByName(SH_PROC)
    If ws Is Nothing Then Exit Sub
    If ActiveSheet.Name <> SH_PROC Then ws.Activate
    r = Selection.Cells(1, 1).Row
    If r < 4 Then
        MsgBox "Поставьте курсор на строку процесса и нажмите «Изменить».", vbInformation, "Процесс"
        Exit Sub
    End If
    gProcEditRow = r
    frmProc.Show
    Exit Sub
EH:
    MsgBox "Не удалось открыть форму процесса: " & Err.Description, vbExclamation, "Процесс"
End Sub

' Красит выделенный диапазон «Графика» выбранным кодом.
' Работает пакетно: значения — одной операцией, заливка — участками одного цвета,
' поэтому большой выделенный блок (несколько сотрудников × несколько дней) ставится быстро.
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
        If shifts(i).Code = NormCode(code) Then
            colr = shifts(i).Color
            isShift = True
        End If
    Next i

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    On Error Resume Next
    Application.Calculation = xlCalculationManual
    On Error GoTo EH

    For Each area In Selection.Areas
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
        If parts.Exists(key) Then
            parts(key) = parts(key) & "," & CStr(c)
        Else
            parts(key) = CStr(c)
        End If
    Next c

    If parts.Exists("WORK") Then
        ApplyCols ws, parts("WORK"), r0, r1, RGB(242, 242, 242)
    End If
    If parts.Exists("OFF") Then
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
    For Each area In Selection.Areas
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
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    For r = 4 To lastE
        id = NormCode(CStr(wsE.Cells(r, 1).Value))
        If Len(id) > 0 Then employeeIds(id) = True
    Next r

    Set keepData = CreateObject("Scripting.Dictionary")
    For rr = 4 To lastR
        oldId = NormCode(CStr(wsR.Cells(rr, 1).Value))
        If Len(oldId) > 0 And employeeIds.Exists(oldId) Then
            keepData(oldId) = wsR.Range(wsR.Cells(rr, ROSTER_FIRST_DAY), _
                wsR.Cells(rr, ROSTER_FIRST_DAY + days - 1)).Value
        End If
    Next rr
    For rr = lastR To 4 Step -1
        oldId = NormCode(CStr(wsR.Cells(rr, 1).Value))
        If Len(oldId) > 0 Then
            If Not employeeIds.Exists(oldId) Then wsR.Rows(rr).Delete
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
            If rosterRows.Exists(NormCode(id)) Then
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
            If keepData.Exists(NormCode(id)) Then
                dayData = keepData(NormCode(id))
                If IsArray(dayData) Then
                    For dayIdx = 1 To days
                        wsR.Cells(dst, ROSTER_FIRST_DAY + dayIdx - 1).Value = dayData(1, dayIdx)
                    Next dayIdx
                End If
            End If
        End If
    Next r

    Application.EnableEvents = True
    Application.ScreenUpdating = True
    SyncRoster = added
    Exit Function
EH:
    Application.EnableEvents = True
    Application.ScreenUpdating = True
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
    gProdBaseRow = 0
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
    Set ws = ShByName(SH_PROC)
    If ws Is Nothing Then Exit Sub
    last = LastProcRow(ws)
    If last < 4 Then Exit Sub

    n = 0
    ReDim rows(1 To last - 3)
    ReDim keys(1 To last - 3)
    For r = 4 To last
        If HasVal(ws.Cells(r, 4).Value) Or HasVal(ws.Cells(r, 5).Value) Then
            n = n + 1
            rows(n) = r
            keys(n) = ProcStartKey(ws.Cells(r, 8).Value)
        End If
    Next r
    If n < 2 Then Exit Sub

    ' сортировка вставками по ключу (процессы без даты — в конец)
    For i = 2 To n
        tmp = rows(i)
        tk = keys(i)
        j = i - 1
        Do While j >= 1
            If keys(j) > tk Then
                rows(j + 1) = rows(j)
                keys(j + 1) = keys(j)
                j = j - 1
            Else
                Exit Do
            End If
        Loop
        rows(j + 1) = tmp
        keys(j + 1) = tk
    Next i

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Dim buf As Variant, outArr As Variant
    ReDim buf(1 To n, 1 To 17)
    ReDim outArr(1 To n, 1 To 17)
    For i = 1 To n
        buf = ws.Range(ws.Cells(rows(i), 1), ws.Cells(rows(i), 17)).Value
        For j = 1 To 17
            outArr(i, j) = buf(1, j)
        Next j
    Next i
    ws.Range(ws.Cells(4, 1), ws.Cells(3 + n, 17)).Value = outArr
    ' Удаляем остаток старых строк, иначе после уплотнения списка процессы
    ' в хвосте дублировались бы.
    If 4 + n <= last Then
        ws.Range(ws.Cells(4 + n, 1), ws.Cells(last, 17)).ClearContents
        ws.Range(ws.Cells(4 + n, 16), ws.Cells(last, 16)).Interior.Pattern = xlNone
    End If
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
    Set ws = ShByName(SH_PROC)
    If ws Is Nothing Then Exit Sub
    last = LastProcRow(ws)
    If last < 4 Then Exit Sub

    n = 0
    ReDim rows(1 To last - 3)
    ReDim keys(1 To last - 3)
    ReDim lineKeys(1 To last - 3)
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
        End If
    Next r
    If n < 2 Then Exit Sub

    For i = 2 To n
        tmp = rows(i)
        tk = keys(i)
        tmpS = lineKeys(i)
        j = i - 1
        Do While j >= 1
            If lineKeys(j) > tmpS Or (lineKeys(j) = tmpS And keys(j) > tk) Then
                rows(j + 1) = rows(j)
                keys(j + 1) = keys(j)
                lineKeys(j + 1) = lineKeys(j)
                j = j - 1
            Else
                Exit Do
            End If
        Loop
        rows(j + 1) = tmp
        keys(j + 1) = tk
        lineKeys(j + 1) = tmpS
    Next i

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Dim buf As Variant, outArr As Variant
    ReDim buf(1 To n, 1 To 17)
    ReDim outArr(1 To n, 1 To 17)
    For i = 1 To n
        buf = ws.Range(ws.Cells(rows(i), 1), ws.Cells(rows(i), 17)).Value
        For j = 1 To 17
            outArr(i, j) = buf(1, j)
        Next j
    Next i
    ws.Range(ws.Cells(4, 1), ws.Cells(3 + n, 17)).Value = outArr
    If 4 + n <= last Then
        ws.Range(ws.Cells(4 + n, 1), ws.Cells(last, 17)).ClearContents
        ws.Range(ws.Cells(4 + n, 16), ws.Cells(last, 16)).Interior.Pattern = xlNone
    End If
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

' Перерисовать «Гант», если он уже нарисован
Public Sub RefreshGanttIfDrawn()
    Dim wsG As Worksheet
    On Error Resume Next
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
        If del.Exists(r) Then ws.Rows(r).Delete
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
    Set ws = ShByName(SH_ROSTER)
    If ws Is Nothing Then Exit Sub

    Dim hol As Object
    Set hol = HolidaysCache()

    Dim shifts() As ShiftRec, nSh As Long, shiftCol() As Long
    ReadShifts ShByName(SH_SHIFT), shifts, nSh

    Dim days As Long, c As Long, r As Long, last As Long
    Dim i As Long, dt As Date, code As String, colr As Long, idx As Long
    Dim dayCol As Long, dayOff As Boolean, firstDay As Long, lastDay As Long
    Dim act As Object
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
            ws.Cells(2, c).Value = Weekday(dt, vbMonday)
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
            code = Trim$(CStr(ws.Cells(r, 3).Value))
            PaintTeamCell ws.Cells(r, 3), code
            If Not act.Exists(NormCode(CStr(ws.Cells(r, 1).Value))) Then
                ws.Cells(r, 2).Font.Color = RGB(150, 150, 150)
            Else
                ws.Cells(r, 2).Font.Color = RGB(0, 0, 0)
            End If
            For c = firstDay To lastDay
                If IsDate(ws.Cells(3, c).Value) Then
                    dt = CDate(ws.Cells(3, c).Value)
                    dayOff = IsDayOff(dt, hol)
                    code = ShiftCodeFromCell(ws.Cells(r, c).Value)
                    colr = -1
                    For i = 1 To nSh
                        If shifts(i).Code = code Then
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
                End If
            Next c
        End If
    Next r

    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Exit Sub
EH:
    Application.EnableEvents = True
    Application.ScreenUpdating = True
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
