Option Explicit

Public Const SH_SET As String = "Настройки"
Public Const SH_LINES As String = "Линии"
Public Const SH_PROD As String = "Продукты"
Public Const SH_MAT As String = "Сырьё"
Public Const SH_REC As String = "Рецептуры"
Public Const SH_EMP As String = "Сотрудники"
Public Const SH_SHIFT As String = "Смены"
Public Const SH_HOL As String = "Праздники"
Public Const SH_ROSTER As String = "График"
Public Const SH_PROC As String = "Процессы"
Public Const SH_GANTT As String = "Гант"
Public Const SH_SUM As String = "Сводка"
Public Const SH_HELP As String = "Справка"
Public Const SH_CFG As String = "Конфигураторы"

' Схема листа «График»: A ID, B ФИО, C Смена (бригада), D Цех, дни — начиная с E
Public Const ROSTER_SHIFT_COL As Long = 3
Public Const ROSTER_SHOP_COL As Long = 4
Public Const ROSTER_FIRST_DAY As Long = 5

Public gDateRow As Long

' Строка, которую открывает форма процесса (0 = новый процесс)
Public gProcEditRow As Long
' Строки для форм продукта и сотрудника (0 = новый)
Public gProdEditRow As Long
Public gProdBaseRow As Long
Public gEmpEditRow As Long
Private mHol As Object

Public Type ShiftRec
    Code As String
    Name As String
    StartMin As Long
    EndMin As Long
    BreakMin As Long
    Color As Long
    Coef As Double
    Active As Boolean
End Type

Public Type LineRec
    Code As String
    Name As String
    Kind As String
    Speed As Double
    Streams As Double
    People As Double
    Color As Long
    Active As Boolean
    Shop As String
End Type

Public Type ProdRec
    Code As String
    Name As String
    ShortName As String
    Mark As String
    Kind As String
    ProdView As String
    Unit As String
    Width As Double
    Thick As Double
    InitThick As Double
    CalcThick As Double
    Edges As Boolean
    EdgeWidth As Double
    Streams As Double
    CalcWidth As Double
    Density As Double
    Speed As Double
    People As Double
    SetupMin As Long
    Active As Boolean
End Type

Public Type ProcRec
    Row As Long
    ID As String
    OrderNo As String
    Client As String
    LineCode As String
    ProdCode As String
    Qty As Double
    Unit As String
    StartDt As Date
    People As Double
    Speed As Double
    Streams As Double
    Color As Long
    HasColor As Boolean
    Note As String
    DurMin As Long
    EndDt As Date
    Status As String
    Msg As String
    Shop As String
End Type

Public Function ShByName(ByVal nm As String) As Worksheet
    On Error Resume Next
    Set ShByName = ThisWorkbook.Worksheets(nm)
    On Error GoTo 0
End Function

Public Function LastRowOf(ByVal ws As Worksheet, ByVal col As Long) As Long
    If ws Is Nothing Then Exit Function
    LastRowOf = ws.Cells(ws.Rows.Count, col).End(xlUp).Row
End Function

Public Function HasVal(ByVal v As Variant) As Boolean
    If IsEmpty(v) Then Exit Function
    If IsError(v) Then Exit Function
    HasVal = (Len(Trim$(CStr(v))) > 0)
End Function

Public Function AsDbl(ByVal v As Variant, Optional ByVal def As Double = 0) As Double
    If IsNumeric(v) And Not IsEmpty(v) Then
        AsDbl = CDbl(v)
    Else
        AsDbl = def
    End If
End Function

Public Function AsLng(ByVal v As Variant, Optional ByVal def As Long = 0) As Long
    If IsNumeric(v) And Not IsEmpty(v) Then
        AsLng = CLng(v)
    Else
        AsLng = def
    End If
End Function

Public Function NormCode(ByVal s As String) As String
    NormCode = UCase$(Trim$(s))
End Function

Public Function StepMinutes() As Long
    Dim s As String
    s = LCase$(Trim$(CStr(ShByName(SH_SET).Range("B5").Value)))
    If InStr(s, "30") > 0 Then
        StepMinutes = 30
    Else
        StepMinutes = 60
    End If
End Function

Public Function HorizonStart() As Date
    HorizonStart = CDate(ShByName(SH_SET).Range("B3").Value)
End Function

Public Function HorizonDays() As Long
    HorizonDays = AsLng(ShByName(SH_SET).Range("B4").Value, 31)
End Function

Public Function RoundUpTo(ByVal x As Double, ByVal step As Double) As Double
    If step <= 0 Then
        RoundUpTo = x
        Exit Function
    End If
    RoundUpTo = Int(x / step) * step
    If RoundUpTo < x - 0.0000001 Then RoundUpTo = RoundUpTo + step
End Function

Public Function DateKey(ByVal dt As Date) As String
    DateKey = CStr(CLng(Int(CDbl(dt))))
End Function

Public Function SampleColor(ByVal cell As Range, ByVal def As Long) As Long
    If cell.Interior.Pattern <> xlNone Then
        SampleColor = cell.Interior.Color
    Else
        SampleColor = def
    End If
End Function

Public Function ShiftCodeFromCell(ByVal v As Variant) As String
    Dim s As String, p As Long
    If IsEmpty(v) Then Exit Function
    If IsError(v) Then Exit Function
    s = UCase$(Trim$(CStr(v)))
    If Len(s) = 0 Then Exit Function
    p = InStr(s, " ")
    If p > 0 Then s = Left$(s, p - 1)
    ShiftCodeFromCell = Left$(s, 1)
End Function

Public Function TimeToMin(ByVal v As Variant) As Long
    If IsEmpty(v) Then Exit Function
    If IsDate(v) Then
        TimeToMin = Hour(CDate(v)) * 60 + Minute(CDate(v))
    ElseIf IsNumeric(v) Then
        TimeToMin = CLng(CDbl(v) * 1440) Mod 1440
    End If
End Function

Public Function MinD(ByVal a As Date, ByVal b As Date) As Date
    If a < b Then MinD = a Else MinD = b
End Function

Public Function MaxD(ByVal a As Date, ByVal b As Date) As Date
    If a > b Then MaxD = a Else MaxD = b
End Function

Public Function ShiftLenMin(ByRef s As ShiftRec) As Long
    If s.EndMin > s.StartMin Then
        ShiftLenMin = s.EndMin - s.StartMin
    ElseIf s.EndMin < s.StartMin Then
        ShiftLenMin = 1440 - s.StartMin + s.EndMin
    Else
        ShiftLenMin = 1440
    End If
End Function

Public Function FormatMin(ByVal m As Long) As String
    m = m Mod 1440
    FormatMin = Format$(m \ 60, "00") & ":" & Format$(m Mod 60, "00")
End Function

Public Function TextColorFor(ByVal bg As Long) As Long
    Dim rr As Long, gg As Long, bb As Long, lum As Double
    rr = bg Mod 256
    gg = (bg \ 256) Mod 256
    bb = (bg \ 65536) Mod 256
    lum = (rr * 299 + gg * 587 + bb * 114) / 1000
    If lum > 150 Then
        TextColorFor = RGB(0, 0, 0)
    Else
        TextColorFor = RGB(255, 255, 255)
    End If
End Function

Public Function EmptyShift() As ShiftRec
    EmptyShift.Code = ""
    EmptyShift.Active = False
End Function

Public Function EmptyProc() As ProcRec
    EmptyProc.Status = ""
    EmptyProc.Msg = ""
End Function

Public Sub ReadShifts(ByVal ws As Worksheet, ByRef shifts() As ShiftRec, ByRef n As Long)
    Dim r As Long, last As Long
    Dim s As ShiftRec
    n = 0
    ReDim shifts(1 To 1)
    If ws Is Nothing Then Exit Sub
    last = LastRowOf(ws, 1)
    For r = 4 To last
        s = EmptyShift()
        s.Code = NormCode(CStr(ws.Cells(r, 1).Value))
        If Len(s.Code) > 0 Then
            s.Name = CStr(ws.Cells(r, 2).Value)
            s.StartMin = TimeToMin(ws.Cells(r, 3).Value)
            s.EndMin = TimeToMin(ws.Cells(r, 4).Value)
            s.BreakMin = AsLng(ws.Cells(r, 5).Value)
            s.Color = SampleColor(ws.Cells(r, 6), RGB(255, 255, 255))
            s.Coef = AsDbl(ws.Cells(r, 7).Value, 1)
            s.Active = (NormCode(CStr(ws.Cells(r, 8).Value)) <> "НЕТ")
            If s.Active Then
                n = n + 1
                ReDim Preserve shifts(1 To n)
                shifts(n) = s
            End If
        End If
    Next r
End Sub

Public Function GetShiftFor(ByVal dt As Date, ByRef shifts() As ShiftRec, ByVal n As Long, ByRef code As String, ByRef shiftDate As Date) As Boolean
    Dim i As Long, m As Long, d0 As Date
    m = Hour(dt) * 60 + Minute(dt)
    d0 = DateSerial(Year(dt), Month(dt), Day(dt))
    For i = 1 To n
        If shifts(i).Active Then
            If shifts(i).StartMin < shifts(i).EndMin Then
                If m >= shifts(i).StartMin And m < shifts(i).EndMin Then
                    code = shifts(i).Code
                    shiftDate = d0
                    GetShiftFor = True
                    Exit Function
                End If
            Else
                If m >= shifts(i).StartMin Then
                    code = shifts(i).Code
                    shiftDate = d0
                    GetShiftFor = True
                    Exit Function
                ElseIf m < shifts(i).EndMin Then
                    code = shifts(i).Code
                    shiftDate = d0 - 1
                    GetShiftFor = True
                    Exit Function
                End If
            End If
        End If
    Next i
End Function

Public Function ShiftOverlap(ByVal aStart As Date, ByVal aEnd As Date, ByVal shiftDate As Date, ByRef s As ShiftRec) As Double
    Dim s1 As Date, e1 As Date, ov As Double
    s1 = shiftDate + s.StartMin / 1440#
    If s.EndMin > s.StartMin Then
        e1 = shiftDate + s.EndMin / 1440#
    ElseIf s.EndMin < s.StartMin Then
        e1 = shiftDate + 1# + s.EndMin / 1440#
    Else
        e1 = shiftDate + 1#
    End If
    ov = (CDbl(MinD(aEnd, e1)) - CDbl(MaxD(aStart, s1))) * 1440#
    If ov < 0 Then ov = 0
    ShiftOverlap = ov
End Function

Public Function IsShiftCode(ByVal code As String, ByRef shifts() As ShiftRec, ByVal n As Long) As Boolean
    Dim i As Long
    For i = 1 To n
        If shifts(i).Code = code Then
            IsShiftCode = True
            Exit Function
        End If
    Next i
End Function

Public Function GetLine(ByVal code As String) As LineRec
    Dim ws As Worksheet, r As Long, last As Long, c As String
    Set ws = ShByName(SH_LINES)
    c = NormCode(code)
    If Len(c) = 0 Or ws Is Nothing Then Exit Function
    last = LastRowOf(ws, 1)
    For r = 4 To last
        If NormCode(CStr(ws.Cells(r, 1).Value)) = c Then
            GetLine.Code = c
            GetLine.Name = CStr(ws.Cells(r, 2).Value)
            GetLine.Kind = Trim$(CStr(ws.Cells(r, 3).Value))
            GetLine.Speed = AsDbl(ws.Cells(r, 4).Value)
            GetLine.Streams = AsDbl(ws.Cells(r, 5).Value)
            GetLine.People = AsDbl(ws.Cells(r, 6).Value)
            GetLine.Color = SampleColor(ws.Cells(r, 7), RGB(91, 155, 213))
            GetLine.Active = (NormCode(CStr(ws.Cells(r, 8).Value)) <> "НЕТ")
            GetLine.Shop = ShopName(CStr(ws.Cells(r, 9).Value))
            Exit Function
        End If
    Next r
End Function

Public Function GetProduct(ByVal code As String) As ProdRec
    Dim ws As Worksheet, r As Long, last As Long, c As String
    Set ws = ShByName(SH_PROD)
    c = NormCode(code)
    If Len(c) = 0 Or ws Is Nothing Then Exit Function
    last = LastRowOf(ws, 1)
    For r = 4 To last
        If NormCode(CStr(ws.Cells(r, 1).Value)) = c Then
            GetProduct.Code = c
            GetProduct.Name = CStr(ws.Cells(r, 2).Value)
            GetProduct.ShortName = Trim$(CStr(ws.Cells(r, 3).Value))
            If Len(GetProduct.ShortName) = 0 Then GetProduct.ShortName = GetProduct.Name
            GetProduct.Mark = Trim$(CStr(ws.Cells(r, 4).Value))
            GetProduct.Kind = Trim$(CStr(ws.Cells(r, 5).Value))
            GetProduct.ProdView = Trim$(CStr(ws.Cells(r, 6).Value))
            GetProduct.Unit = CStr(ws.Cells(r, 7).Value)
            GetProduct.Width = AsDbl(ws.Cells(r, 8).Value)
            GetProduct.Thick = AsDbl(ws.Cells(r, 9).Value)
            GetProduct.InitThick = AsDbl(ws.Cells(r, 10).Value)
            GetProduct.CalcThick = AsDbl(ws.Cells(r, 11).Value)
            GetProduct.Edges = (NormCode(CStr(ws.Cells(r, 12).Value)) <> "НЕТ")
            GetProduct.EdgeWidth = AsDbl(ws.Cells(r, 13).Value)
            GetProduct.Streams = AsDbl(ws.Cells(r, 14).Value)
            GetProduct.CalcWidth = AsDbl(ws.Cells(r, 15).Value)
            GetProduct.Density = AsDbl(ws.Cells(r, 16).Value)
            GetProduct.Speed = AsDbl(ws.Cells(r, 17).Value)
            GetProduct.People = AsDbl(ws.Cells(r, 18).Value)
            GetProduct.SetupMin = AsLng(ws.Cells(r, 19).Value)
            GetProduct.Active = (NormCode(CStr(ws.Cells(r, 20).Value)) <> "НЕТ")
            Exit Function
        End If
    Next r
End Function

Public Function ReadBlock(ByVal ws As Worksheet, ByVal firstRow As Long, ByVal nCols As Long) As Variant
    Dim last As Long
    If ws Is Nothing Then Exit Function
    last = LastRowOf(ws, 1)
    If last < firstRow Then Exit Function
    ReadBlock = ws.Range(ws.Cells(firstRow, 1), ws.Cells(last, nCols)).Value
End Function

Public Function FindCode(ByVal arr As Variant, ByVal code As String, ByVal col As Long) As Long
    Dim i As Long
    If IsEmpty(arr) Then Exit Function
    If Not IsArray(arr) Then Exit Function
    For i = LBound(arr, 1) To UBound(arr, 1)
        If NormCode(CStr(arr(i, col))) = NormCode(code) Then
            FindCode = i
            Exit Function
        End If
    Next i
End Function

Public Function AddMsg(ByVal oldMsg As String, ByVal newMsg As String) As String
    If Len(oldMsg) = 0 Then
        AddMsg = newMsg
    ElseIf InStr(oldMsg, newMsg) = 0 Then
        AddMsg = oldMsg & "; " & newMsg
    Else
        AddMsg = oldMsg
    End If
End Function

Public Function NumText(ByVal x As Double) As String
    NumText = CStr(Round(x, 1))
End Function

Public Function StatusPriority(ByVal st As String) As Long
    Select Case st
        Case "": StatusPriority = 0
        Case "ОК": StatusPriority = 1
        Case "Вне смены": StatusPriority = 2
        Case "Выходные": StatusPriority = 3
        Case "Вне горизонта": StatusPriority = 4
        Case "Нехватка людей": StatusPriority = 5
        Case "Конфликт процессов": StatusPriority = 6
        Case "Ошибка": StatusPriority = 7
        Case Else: StatusPriority = 0
    End Select
End Function

Public Sub SetStatus(ByRef P As ProcRec, ByVal st As String)
    If StatusPriority(st) > StatusPriority(P.Status) Then P.Status = st
End Sub

' ---------- типы линии и цеха ----------

' Лист-справочник «Конфигураторы»: четыре зоны в колонках A, E, I, M

Public Function CfgCol(ByVal zone As Long) As Long
    CfgCol = 1 + (zone - 1) * 4
End Function

Public Function CfgZoneName(ByVal zone As Long) As String
    Select Case zone
        Case 1: CfgZoneName = "Цеха и участки"
        Case 2: CfgZoneName = "Типы линий"
        Case 3: CfgZoneName = "Марки"
        Case 4: CfgZoneName = "Единицы измерения"
        Case Else: CfgZoneName = "Справочник"
    End Select
End Function

' Зона по номеру колонки (1..15). Вне зон — 0.
Public Function CfgZoneOf(ByVal col As Long) As Long
    CfgZoneOf = 0
    If col >= 1 And col <= 15 Then CfgZoneOf = ((col - 1) \ 4) + 1
End Function

' Список активных значений зоны через запятую (пусто = зона не заполнена)
Public Function CfgList(ByVal zone As Long) As String
    Dim ws As Worksheet, r As Long, last As Long, c As Long, s As String, nm As String
    CfgList = ""
    Set ws = ShByName(SH_CFG)
    If ws Is Nothing Then Exit Function
    c = CfgCol(zone)
    last = LastRowOf(ws, c)
    s = ""
    For r = 4 To last
        nm = Trim$(CStr(ws.Cells(r, c).Value))
        If Len(nm) > 0 Then
            If NormCode(CStr(ws.Cells(r, c + 1).Value)) <> "НЕТ" Then
                If Len(s) = 0 Then s = nm Else s = s & "," & nm
            End If
        End If
    Next r
    CfgList = s
End Function

Public Function CfgExists(ByVal zone As Long, ByVal nm As String) As Boolean
    Dim ws As Worksheet, r As Long, last As Long, c As Long
    CfgExists = False
    Set ws = ShByName(SH_CFG)
    If ws Is Nothing Then Exit Function
    c = CfgCol(zone)
    last = LastRowOf(ws, c)
    For r = 4 To last
        If NormCode(CStr(ws.Cells(r, c).Value)) = NormCode(nm) Then
            CfgExists = True
            Exit Function
        End If
    Next r
End Function

' Добавить значение в справочник, если его там ещё нет
Public Sub CfgEnsure(ByVal zone As Long, ByVal nm As String)
    Dim ws As Worksheet, r As Long, c As Long
    nm = Trim$(nm)
    If Len(nm) = 0 Then Exit Sub
    Set ws = ShByName(SH_CFG)
    If ws Is Nothing Then Exit Sub
    c = CfgCol(zone)
    If CfgExists(zone, nm) Then Exit Sub
    r = LastRowOf(ws, c) + 1
    If r < 4 Then r = 4
    ws.Cells(r, c).Value = nm
    ws.Cells(r, c + 1).Value = "Да"
End Sub

' Публичные обёртки для формы продукта
Public Sub EnsureMark(ByVal nm As String)
    CfgEnsure 3, nm
End Sub

Public Sub EnsureUnit(ByVal nm As String)
    CfgEnsure 4, nm
End Sub

Public Function MarkList() As String
    MarkList = CfgList(3)
End Function

Public Function UnitList() As String
    UnitList = CfgList(4)
End Function

' Если справочник пуст — встроенный список, чтобы формы не оставались пустыми
Public Function KindList() As String
    Dim s As String
    s = CfgList(2)
    If Len(s) = 0 Then s = "ПЭ,Адгезив,ЛУЭ,Битум,Нарезка,Праймер"
    KindList = s
End Function

Public Function ShopList() As String
    Dim s As String
    s = CfgList(1)
    If Len(s) = 0 Then s = "Основной,Праймер"
    ShopList = s
End Function

' Цех: пусто = «Основной»
Public Function ShopName(ByVal s As String) As String
    Dim t As String
    t = Trim$(s)
    If Len(t) = 0 Then
        ShopName = "Основной"
    ElseIf NormCode(t) = "ПРАЙМЕР" Then
        ShopName = "Праймер"
    Else
        ShopName = t
    End If
End Function

' Тип линии (ПЭ / Адгезив / ЛУЭ …) должен совпадать у линии и у продукта
Public Function LineAllowsType(ByVal lineType As String, ByVal prodType As String) As Boolean
    Dim a As String, b As String
    a = NormCode(lineType)
    b = NormCode(prodType)
    If Len(a) = 0 Or Len(b) = 0 Then
        LineAllowsType = True
        Exit Function
    End If
    If InStr(a, "*") > 0 Then
        LineAllowsType = True
        Exit Function
    End If
    LineAllowsType = (a = b)
End Function

' Список кодов линий, подходящих продукту (по типу и по цеху, если цех задан)
Public Function LineCodesForProd(ByVal prodCode As String, ByVal shop As String) As String
    Dim ws As Worksheet, r As Long, last As Long, kind As String
    Dim code As String, lnShop As String
    LineCodesForProd = ""
    Set ws = ShByName(SH_LINES)
    If ws Is Nothing Then Exit Function
    kind = GetProduct(prodCode).Kind
    last = LastRowOf(ws, 1)
    If Len(Trim$(shop)) > 0 Then shop = ShopName(shop)
    For r = 4 To last
        code = NormCode(CStr(ws.Cells(r, 1).Value))
        If Len(code) > 0 Then
            If NormCode(CStr(ws.Cells(r, 8).Value)) <> "НЕТ" Then
                If LineAllowsType(CStr(ws.Cells(r, 3).Value), kind) Then
                    lnShop = ShopName(CStr(ws.Cells(r, 9).Value))
                    If Len(Trim$(shop)) = 0 Or lnShop = shop Then
                        LineCodesForProd = LineCodesForProd & IIf(Len(LineCodesForProd) > 0, "|", "") & code
                    End If
                End If
            End If
        End If
    Next r
End Function


' Расчётная толщина: толщина продукции − начальная толщина (толщина слоя адгезива)
Public Function ProdCalcThick(ByVal thick As Double, ByVal initThick As Double) As Double
    Dim v As Double
    v = thick - initThick
    If v < 0 Then v = 0
    ProdCalcThick = Round(v, 2)
End Function

' Расчётная ширина: 1 ручей -> ширина + кромка×2; N ручьёв -> (ширина×N + кромка×2)/N
Public Function ProdCalcWidth(ByVal width As Double, ByVal streams As Double, _
        ByVal edges As Boolean, ByVal edgeWidth As Double) As Double
    Dim n As Double
    If width <= 0 Then Exit Function
    If Not edges Or edgeWidth <= 0 Then
        ProdCalcWidth = Round(width, 2)
        Exit Function
    End If
    n = streams
    If n < 1 Then n = 1
    ProdCalcWidth = Round((width * n + edgeWidth * 2) / n, 2)
End Function

' Проверка пары «линия + продукт» в строке листа «Процессы» (без MsgBox)
Public Function CheckProcPair(ByVal lineCode As String, ByVal prodCode As String) As String
    Dim lr As LineRec, pr As ProdRec
    CheckProcPair = ""
    lr = GetLine(lineCode)
    pr = GetProduct(prodCode)
    If Len(lr.Code) = 0 Or Len(pr.Code) = 0 Then Exit Function
    If Not LineAllowsType(lr.Kind, pr.Kind) Then
        CheckProcPair = "Линия " & lr.Code & " («" & lr.Kind & "») не подходит продукту «" & _
                       pr.Name & "» («" & pr.Kind & "»)"
    End If
End Function

' ---------- выходные и праздники ----------

Public Function DateOnlyKey(ByVal dt As Date) As Long
    DateOnlyKey = CLng(Int(CDbl(dt)))
End Function

Public Function LoadHolidays() As Object
    Dim d As Object, ws As Worksheet
    Dim r As Long, last As Long, v As Variant
    Set d = CreateObject("Scripting.Dictionary")
    Set ws = ShByName(SH_HOL)
    If ws Is Nothing Then
        Set LoadHolidays = d
        Exit Function
    End If
    last = LastRowOf(ws, 1)
    For r = 4 To last
        v = ws.Cells(r, 1).Value
        If IsDate(v) Then
            d(CStr(DateOnlyKey(CDate(v)))) = True
        ElseIf IsNumeric(v) Then
            If CDbl(v) > 1000 Then d(CStr(DateOnlyKey(CDate(CDbl(v))))) = True
        End If
    Next r
    Set LoadHolidays = d
End Function

Public Function IsWeekendDay(ByVal dt As Date) As Boolean
    Dim w As Long
    w = Weekday(dt, vbMonday)
    IsWeekendDay = (w >= 6)
End Function

Public Function IsDayOff(ByVal dt As Date, ByVal hol As Object) As Boolean
    If IsWeekendDay(dt) Then
        IsDayOff = True
        Exit Function
    End If
    If hol Is Nothing Then Exit Function
    If hol.Exists(CStr(DateOnlyKey(dt))) Then IsDayOff = True
End Function

' Цвет кода графика
Public Function CodeColor(ByVal code As String) As Long
    Select Case NormCode(code)
        Case "Д": CodeColor = RGB(255, 242, 204)
        Case "Н": CodeColor = RGB(221, 235, 247)
        Case "В": CodeColor = RGB(242, 242, 242)
        Case "Б": CodeColor = RGB(255, 199, 206)
        Case "О": CodeColor = RGB(198, 239, 206)
        Case "С": CodeColor = RGB(217, 210, 233)
        Case Else: CodeColor = RGB(255, 255, 255)
    End Select
End Function

Public Function OffDayColor() As Long
    OffDayColor = RGB(252, 228, 214)
End Function

Public Function OffDayNightColor() As Long
    OffDayNightColor = RGB(248, 203, 173)
End Function

' ---------- смены-бригады (лист «Настройки», колонки F/G) ----------

Public Function TeamNameAt(ByVal idx As Long) As String
    Dim ws As Worksheet
    Set ws = ShByName(SH_SET)
    If ws Is Nothing Then Exit Function
    If idx < 1 Then Exit Function
    TeamNameAt = Trim$(CStr(ws.Cells(2 + idx, 6).Value))
End Function

Public Function TeamCount() As Long
    Dim ws As Worksheet, r As Long, n As Long
    Set ws = ShByName(SH_SET)
    If ws Is Nothing Then Exit Function
    For r = 3 To 20
        If Len(Trim$(CStr(ws.Cells(r, 6).Value))) > 0 Then n = n + 1
    Next r
    TeamCount = n
End Function

' Цвет бригады по названию; не найдено — 0
Public Function TeamColor(ByVal nm As String) As Long
    Dim ws As Worksheet, r As Long, t As String
    Set ws = ShByName(SH_SET)
    If ws Is Nothing Then Exit Function
    t = NormCode(nm)
    If Len(t) = 0 Then Exit Function
    For r = 3 To 20
        If NormCode(CStr(ws.Cells(r, 6).Value)) = t Then
            If ws.Cells(r, 7).Interior.Pattern <> xlNone Then
                TeamColor = ws.Cells(r, 7).Interior.Color
            End If
            Exit Function
        End If
    Next r
End Function

' Цех по названию бригады: «Праймер» — праймерный, остальные — основной
Public Function ShopForTeam(ByVal nm As String) As String
    If NormCode(nm) = "ПРАЙМЕР" Then
        ShopForTeam = "Праймер"
    Else
        ShopForTeam = "Основной"
    End If
End Function

' ---------- палитра цветов процессов (лист «Настройки», колонки C/D) ----------

Public Function PaletteSize() As Long
    PaletteSize = 20
End Function

' Цвет из палитры по номеру 1..20
Public Function PaletteColor(ByVal idx As Long) As Long
    Dim ws As Worksheet
    If idx < 1 Or idx > PaletteSize() Then idx = 1
    Set ws = ShByName(SH_SET)
    If ws Is Nothing Then
        PaletteColor = RGB(200, 200, 200)
        Exit Function
    End If
    PaletteColor = ws.Cells(2 + idx, 4).Interior.Color
End Function

Public Function RandomColorIndex() As Long
    Static seeded As Boolean
    If Not seeded Then
        Randomize
        seeded = True
    End If
    RandomColorIndex = Int(Rnd() * PaletteSize()) + 1
End Function

' Номер цвета, записанный в «Процессах» (0 = не задан)
Public Function ProcColorIndex(ByVal r As Long) As Long
    Dim ws As Worksheet, v As Variant, idx As Long
    If r < 4 Then Exit Function
    Set ws = ShByName(SH_PROC)
    If ws Is Nothing Then Exit Function
    v = ws.Cells(r, 12).Value
    If HasVal(v) Then
        If IsNumeric(v) Then
            idx = CLng(Val(CStr(v)))
            If idx >= 1 And idx <= PaletteSize() Then ProcColorIndex = idx
        End If
    End If
End Function

' Записать номер цвета и залить клетку «Цвет»
Public Sub ApplyProcColor(ByVal r As Long, ByVal idx As Long)
    Dim ws As Worksheet
    If r < 4 Then Exit Sub
    If idx < 1 Or idx > PaletteSize() Then idx = 1
    Set ws = ShByName(SH_PROC)
    If ws Is Nothing Then Exit Sub
    With ws.Cells(r, 12)
        .Value = idx
        .NumberFormat = "0"
        .HorizontalAlignment = xlCenter
        .Interior.Color = PaletteColor(idx)
    End With
End Sub

' Если цвет не задан — поставить случайный из палитры
Public Sub EnsureProcColor(ByVal r As Long)
    Dim idx As Long
    idx = ProcColorIndex(r)
    If idx = 0 Then idx = RandomColorIndex()
    ApplyProcColor r, idx
End Sub

' Проверка пары «линия + продукт» в строке листа «Процессы» — пишет предупреждение в «Статус»
Public Sub CheckProcRow(ByVal r As Long)
    Dim ws As Worksheet, txt As String
    If r < 4 Then Exit Sub
    Set ws = ShByName(SH_PROC)
    If ws Is Nothing Then Exit Sub
    txt = CheckProcPair(CStr(ws.Cells(r, 4).Value), CStr(ws.Cells(r, 5).Value))
    If Len(txt) > 0 Then
        ws.Cells(r, 16).Value = "Ошибка"
        ws.Cells(r, 17).Value = txt
        ws.Cells(r, 16).Interior.Color = RGB(255, 199, 206)
        ws.Cells(r, 16).Font.Color = RGB(150, 0, 0)
    End If
End Sub

' ---------- кэш праздников ----------

Public Sub ResetHolidays()
    Set mHol = Nothing
End Sub

Public Function HolidaysCache() As Object
    If mHol Is Nothing Then Set mHol = LoadHolidays()
    Set HolidaysCache = mHol
End Function

' Первая дата-выходной внутри интервала [a; b). 0 = нет
Public Function FirstDayOff(ByVal a As Date, ByVal b As Date, ByVal hol As Object) As Date
    Dim d As Date, guard As Long
    d = Int(a)
    Do While d < b
        If IsDayOff(d, hol) Then
            FirstDayOff = d
            Exit Function
        End If
        d = d + 1
        guard = guard + 1
        If guard > 400 Then Exit Do
    Loop
End Function

' Первый момент работы в выходной, где в «Графике» нет людей.
' Возвращает время (0 = такого нет), в slotStart/shiftNum — какая смена не закрыта.
Public Function FirstUnstaffed(ByVal a As Date, ByVal b As Date, _
        ByRef shifts() As ShiftRec, ByVal nSh As Long, ByVal hol As Object, _
        ByVal avail As Object, ByRef slotStart As Date, ByRef shiftNum As Long) As Date
    Dim d As Date, j As Long, ov As Double, cand As Date, best As Date, bestJ As Long
    Dim bestSlot As Date, guard As Long
    d = Int(a)
    Do While d < b
        If IsDayOff(d, hol) Then
            For j = 1 To nSh
                ov = ShiftOverlap(a, b, d, shifts(j))
                If ov > 0.0001 Then
                    If AsDbl(avail(DateKey(d) & "|" & shifts(j).Code)) <= 0.001 Then
                        cand = d + shifts(j).StartMin / 1440#
                        If cand < a Then cand = a
                        If best = 0 Or cand < best Then
                            best = cand
                            bestSlot = d + shifts(j).StartMin / 1440#
                            bestJ = j
                        End If
                    End If
                End If
            Next j
        End If
        d = d + 1
        guard = guard + 1
        If guard > 400 Then Exit Do
    Loop
    If best > 0 Then
        slotStart = bestSlot
        shiftNum = bestJ
    End If
    FirstUnstaffed = best
End Function

' ---------- нумерация процессов ----------

Public Function TrailingNumber(ByVal s As String) As Long
    Dim i As Long, digits As String, ch As String
    For i = Len(s) To 1 Step -1
        ch = Mid$(s, i, 1)
        If ch >= "0" And ch <= "9" Then
            digits = ch & digits
        Else
            Exit For
        End If
    Next i
    If Len(digits) = 0 Then
        TrailingNumber = -1
    ElseIf Len(digits) > 9 Then
        TrailingNumber = -1
    Else
        TrailingNumber = CLng(digits)
    End If
End Function

Public Function LastProcRow(ByVal ws As Worksheet) As Long
    Dim last As Long
    If ws Is Nothing Then Exit Function
    last = LastRowOf(ws, 1)
    If LastRowOf(ws, 4) > last Then last = LastRowOf(ws, 4)
    If LastRowOf(ws, 5) > last Then last = LastRowOf(ws, 5)
    LastProcRow = last
End Function

' Следующий ID: сохраняет стиль существующих (P1 -> P5, 4 -> 5)
Public Function NextProcId(ByVal ws As Worksheet, ByVal last As Long) As String
    Dim r As Long, n As Long, mx As Long, pref As String
    mx = 0
    pref = ""
    For r = 4 To last
        n = TrailingNumber(Trim$(CStr(ws.Cells(r, 1).Value)))
        If n > mx Then
            mx = n
            pref = Left$(Trim$(CStr(ws.Cells(r, 1).Value)), Len(Trim$(CStr(ws.Cells(r, 1).Value))) - Len(CStr(n)))
        End If
    Next r
    NextProcId = pref & Format$(mx + 1, "0")
End Function

' Следующий номер заказа: максимум числовых значений + 1 (уникальный).
' Если числовых номеров нет — начинаем с 1.
Public Function NextOrderNo() As String
    Dim ws As Worksheet, r As Long, last As Long, mx As Double, v As Variant
    Set ws = ShByName(SH_PROC)
    If ws Is Nothing Then Exit Function
    last = LastProcRow(ws)
    mx = 0
    For r = 4 To last
        v = ws.Cells(r, 2).Value
        If IsNumeric(v) And Not IsEmpty(v) Then
            If CDbl(v) > mx Then mx = CDbl(v)
        End If
    Next r
    NextOrderNo = CStr(CLng(mx) + 1)
End Function

Public Sub EnsureProcId(ByVal r As Long)
    Dim ws As Worksheet, id As String
    If r < 4 Then Exit Sub
    Set ws = ShByName(SH_PROC)
    If ws Is Nothing Then Exit Sub
    If HasVal(ws.Cells(r, 1).Value) Then Exit Sub
    If Not HasVal(ws.Cells(r, 4).Value) Then Exit Sub
    If Not HasVal(ws.Cells(r, 5).Value) Then Exit Sub
    id = NextProcId(ws, LastProcRow(ws))
    If Len(id) > 0 Then
        If IsNumeric(id) Then
            ws.Cells(r, 1).Value = CLng(id)
        Else
            ws.Cells(r, 1).Value = id
        End If
    End If
End Sub
