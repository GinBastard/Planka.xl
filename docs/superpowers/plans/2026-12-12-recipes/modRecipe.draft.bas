' ЧЕРНОВИК, в книгу не импортирован (12.12.2026).
' Перед импортом нужны:
'   1) константа SH_REC_ITEMS = "Состав рецептур" в modUtil;
'   2) лист «Состав рецептур» с колонками A–I;
'   3) зона 5 «Способы расчёта» на «Конфигураторах» (CfgCol/CfgList);
'   4) колонка U «Рецептура» на «Продуктах».
Option Explicit

' ===== Рецептуры: расчёт, проверки, покраска (этап 2) =====
'
' Лист «Рецептуры» — шапки: A код, B название, C примечание, D активен.
' Лист «Состав рецептур» — компоненты: A рецептура, B сырьё, C норма,
' D ед. изм., E потери %, F способ, G доля %, H примечание, I активен.
' Продукт ссылается на рецептуру колонкой U на листе «Продукты».

Public Const REC_GEOM As String = "геометрия"
Public Const REC_AREA As String = "площадь"
Public Const REC_METER As String = "на метр"
Public Const REC_PIECE As String = "на штуку"
Public Const REC_HOUR As String = "на час"

' Способы расчёта для форм и проверок. Основной источник — «Конфигураторы», зона 5.
Public Function RecMethodList() As String
    Dim s As String
    s = CfgList(5)
    If Len(s) = 0 Then
        s = REC_GEOM & "," & REC_AREA & "," & REC_METER & "," & REC_PIECE & "," & REC_HOUR
    End If
    RecMethodList = s
End Function

Public Function RecMethodValid(ByVal m As String) As Boolean
    Dim a() As String, i As Long
    a = Split(RecMethodList(), ",")
    For i = LBound(a) To UBound(a)
        If NormCode(a(i)) = NormCode(m) Then
            RecMethodValid = True
            Exit Function
        End If
    Next i
End Function

' Приводит способ к написанию из справочника (пусто — если не найден).
Public Function RecMethodCanon(ByVal m As String) As String
    Dim a() As String, i As Long
    a = Split(RecMethodList(), ",")
    For i = LBound(a) To UBound(a)
        If NormCode(a(i)) = NormCode(m) Then
            RecMethodCanon = Trim$(a(i))
            Exit Function
        End If
    Next i
End Function

' Нужна ли числовая норма для способа
Public Function RecMethodNeedsNorm(ByVal m As String) As Boolean
    Select Case NormCode(m)
        Case NormCode(REC_AREA), NormCode(REC_METER), NormCode(REC_PIECE), NormCode(REC_HOUR)
            RecMethodNeedsNorm = True
    End Select
End Function

' Масса 1 м.п. продукта по его геометрии, кг. 0 — геометрия не заполнена.
Public Function RecipeMassPerMeter(ByVal prodCode As String) As Double
    Dim pr As ProdRec
    pr = GetProduct(prodCode)
    If Len(pr.code) = 0 Then Exit Function
    If pr.CalcWidth <= 0 Or pr.thick <= 0 Or pr.Density <= 0 Then Exit Function
    RecipeMassPerMeter = pr.CalcWidth * pr.thick * pr.Density / 1000
End Function

' Код рецептуры, привязанной к продукту (колонка U листа «Продукты»).
Public Function ProductRecipeCode(ByVal prodCode As String) As String
    Dim ws As Worksheet, r As Long, last As Long, c As String
    Set ws = ShByName(SH_PROD)
    If ws Is Nothing Then Exit Function
    c = NormCode(prodCode)
    If Len(c) = 0 Then Exit Function
    last = LastRowOf(ws, 1)
    For r = 4 To last
        If NormCode(CStr(ws.Cells(r, 1).Value)) = c Then
            ProductRecipeCode = Trim$(CStr(ws.Cells(r, 21).Value))
            Exit Function
        End If
    Next r
End Function

' Есть ли такая активная рецептура в шапках
Public Function RecipeExists(ByVal recCode As String) As Boolean
    Dim ws As Worksheet, r As Long, last As Long
    Set ws = ShByName(SH_REC)
    If ws Is Nothing Then Exit Function
    last = LastRowOf(ws, 1)
    For r = 4 To last
        If NormCode(CStr(ws.Cells(r, 1).Value)) = NormCode(recCode) Then
            If NormCode(CStr(ws.Cells(r, 4).Value)) <> "НЕТ" Then RecipeExists = True
            Exit Function
        End If
    Next r
End Function

' Сколько кг сырья даёт одна строка состава на 1 м.п. продукции.
Public Function RecipeRowQty(ByVal prodCode As String, ByVal method As String, _
        ByVal norm As Double, ByVal share As Double, ByVal loss As Double) As Double

    Dim pr As ProdRec, q As Double
    Select Case NormCode(method)
        Case NormCode(REC_GEOM)
            q = RecipeMassPerMeter(prodCode)
            If share > 0 Then q = q * share / 100
        Case NormCode(REC_AREA)
            pr = GetProduct(prodCode)
            q = norm * (pr.Width / 1000) / 1000
        Case NormCode(REC_METER), NormCode(REC_PIECE), NormCode(REC_HOUR)
            q = norm
        Case Else
            q = 0
    End Select
    If q < 0 Then q = 0
    If loss > 0 Then q = q * (1 + loss / 100)
    RecipeRowQty = q
End Function

' Словарь «код сырья → кг на 1 м.п.» для продукта. Пустой, если рецептуры нет.
Public Function RecipeTotals(ByVal prodCode As String) As Object
    Dim d As Object, ws As Worksheet, r As Long, last As Long
    Dim rec As String, mat As String, q As Double
    Set d = CreateObject("Scripting.Dictionary")
    Set RecipeTotals = d

    rec = ProductRecipeCode(prodCode)
    If Len(rec) = 0 Then Exit Function
    Set ws = ShByName(SH_REC_ITEMS)
    If ws Is Nothing Then Exit Function

    last = LastRowOf(ws, 1)
    For r = 4 To last
        If NormCode(CStr(ws.Cells(r, 1).Value)) = NormCode(rec) Then
            mat = Trim$(CStr(ws.Cells(r, 2).Value))
            If Len(mat) > 0 And NormCode(CStr(ws.Cells(r, 9).Value)) <> "НЕТ" Then
                q = RecipeRowQty(prodCode, CStr(ws.Cells(r, 6).Value), _
                        AsDbl(ws.Cells(r, 3).Value, 0), AsDbl(ws.Cells(r, 7).Value, 0), _
                        AsDbl(ws.Cells(r, 5).Value, 0))
                If q > 0 Then
                    If d.exists(mat) Then
                        d(mat) = d(mat) + q
                    Else
                        d(mat) = q
                    End If
                End If
            End If
        End If
    Next r
End Function

' Суммарный расход конкретного сырья на 1 м.п. продукта.
Public Function RecipeQtyPerMeter(ByVal prodCode As String, ByVal matCode As String) As Double
    Dim d As Object
    Set d = RecipeTotals(prodCode)
    If d.exists(matCode) Then RecipeQtyPerMeter = d(matCode)
End Function

' Строка состава: есть ли проблема. Возвращает текст причины или пусто.
Public Function RecipeRowProblem(ByVal r As Long) As String
    Dim ws As Worksheet
    Dim rec As String, mat As String, m As String
    Dim norm As Double, share As Double

    Set ws = ShByName(SH_REC_ITEMS)
    If ws Is Nothing Then Exit Function

    rec = Trim$(CStr(ws.Cells(r, 1).Value))
    mat = Trim$(CStr(ws.Cells(r, 2).Value))
    m = Trim$(CStr(ws.Cells(r, 6).Value))
    norm = AsDbl(ws.Cells(r, 3).Value, 0)
    share = AsDbl(ws.Cells(r, 7).Value, 0)

    If Len(rec) = 0 Then
        RecipeRowProblem = "не указана рецептура"
        Exit Function
    End If
    If Len(mat) = 0 Then
        RecipeRowProblem = "не указано сырьё"
        Exit Function
    End If
    If Len(RecipeCodeRow(rec)) = 0 Then
        RecipeRowProblem = "нет рецептуры «" & rec & "»"
        Exit Function
    End If
    If MaterialRow(mat) = 0 Then
        RecipeRowProblem = "нет сырья «" & mat & "»"
        Exit Function
    End If
    If Not RecMethodValid(m) Then
        RecipeRowProblem = "неизвестный способ «" & m & "»"
        Exit Function
    End If
    If RecMethodNeedsNorm(m) And norm <= 0 Then
        RecipeRowProblem = "не заполнена норма"
        Exit Function
    End If
    If NormCode(m) = NormCode(REC_GEOM) Then
        If share < 0 Or share > 100 Then
            RecipeRowProblem = "доля вне 0–100%"
            Exit Function
        End If
    End If
End Function

' Номер строки шапки рецептуры по коду (0 — нет).
Public Function RecipeCodeRow(ByVal recCode As String) As Long
    Dim ws As Worksheet, r As Long, last As Long
    Set ws = ShByName(SH_REC)
    If ws Is Nothing Then Exit Function
    last = LastRowOf(ws, 1)
    For r = 4 To last
        If NormCode(CStr(ws.Cells(r, 1).Value)) = NormCode(recCode) Then
            RecipeCodeRow = r
            Exit Function
        End If
    Next r
End Function

' Номер строки сырья по коду (0 — нет). Работает по листу «Сырьё».
Public Function MaterialRow(ByVal matCode As String) As Long
    Dim ws As Worksheet, r As Long, last As Long
    Set ws = ShByName(SH_MAT)
    If ws Is Nothing Then Exit Function
    last = LastRowOf(ws, 1)
    For r = 4 To last
        If NormCode(CStr(ws.Cells(r, 1).Value)) = NormCode(matCode) Then
            MaterialRow = r
            Exit Function
        End If
    Next r
End Function

' Покраска «Состава рецептур»: неактивные — серым, проблемные — красным.
Public Sub PaintRecipes()
    Dim ws As Worksheet, r As Long, last As Long
    Dim band As Range, isActive As Boolean, prob As String
    Dim prev As Boolean

    Set ws = ShByName(SH_REC_ITEMS)
    If ws Is Nothing Then Exit Sub

    prev = Application.EnableEvents
    Application.EnableEvents = False
    On Error GoTo Done
    Application.ScreenUpdating = False

    last = LastRowOf(ws, 1)
    For r = 4 To last
        Set band = ws.Range(ws.Cells(r, 1), ws.Cells(r, 9))
        If Len(Trim$(CStr(ws.Cells(r, 1).Value))) = 0 And _
           Len(Trim$(CStr(ws.Cells(r, 2).Value))) = 0 Then
            band.Font.ColorIndex = xlAutomatic
        Else
            isActive = (NormCode(CStr(ws.Cells(r, 9).Value)) <> "НЕТ")
            prob = RecipeRowProblem(r)
            If Len(prob) > 0 Then
                band.Font.Color = RGB(156, 0, 6)
            ElseIf Not isActive Then
                band.Font.Color = RGB(150, 150, 150)
            Else
                band.Font.ColorIndex = xlAutomatic
            End If
        End If
    Next r

Done:
    Application.ScreenUpdating = True
    Application.EnableEvents = prev
End Sub

' Сводка: проблемные строки, продукты без рецептуры, расход по продуктам.
Public Sub CheckRecipes()
    Dim wsRec As Worksheet, wsIt As Worksheet, wsProd As Worksheet
    Dim r As Long, last As Long, nRec As Long, nItem As Long, nProd As Long
    Dim problems As String, noRec As String, shares As String
    Dim rec As String, prod As String, prob As String
    Dim sumShare As Double, lastRec As String, nRow As Long
    Dim msg As String, i As Long, d As Object

    Set wsRec = ShByName(SH_REC)
    Set wsIt = ShByName(SH_REC_ITEMS)
    Set wsProd = ShByName(SH_PROD)
    If wsRec Is Nothing Or wsIt Is Nothing Or wsProd Is Nothing Then Exit Sub

    ' шапки
    last = LastRowOf(wsRec, 1)
    For r = 4 To last
        If Len(Trim$(CStr(wsRec.Cells(r, 1).Value))) > 0 Then nRec = nRec + 1
    Next r

    ' состав
    last = LastRowOf(wsIt, 1)
    For r = 4 To last
        rec = Trim$(CStr(wsIt.Cells(r, 1).Value))
        If Len(rec) > 0 Or Len(Trim$(CStr(wsIt.Cells(r, 2).Value))) > 0 Then
            nItem = nItem + 1
            prob = RecipeRowProblem(r)
            If Len(prob) > 0 Then
                problems = problems & vbCrLf & "стр. " & r & ": " & prob
            End If
            ' сумма долей по рецептуре
            If NormCode(CStr(wsIt.Cells(r, 6).Value)) = NormCode(REC_GEOM) Then
                If NormCode(rec) <> NormCode(lastRec) Then
                    If Len(lastRec) > 0 And lastRec <> "" Then
                        If Abs(sumShare - 100) > 0.01 Then
                            shares = shares & vbCrLf & lastRec & ": сумма долей " & NumText(sumShare) & "%"
                        End If
                    End If
                    lastRec = rec
                    sumShare = 0
                End If
                sumShare = sumShare + AsDbl(wsIt.Cells(r, 7).Value, 0)
            End If
        End If
    Next r
    If Len(lastRec) > 0 Then
        If Abs(sumShare - 100) > 0.01 Then
            shares = shares & vbCrLf & lastRec & ": сумма долей " & NumText(sumShare) & "%"
        End If
    End If

    ' продукты
    last = LastRowOf(wsProd, 1)
    For r = 4 To last
        prod = Trim$(CStr(wsProd.Cells(r, 1).Value))
        If Len(prod) > 0 Then
            nProd = nProd + 1
            rec = Trim$(CStr(wsProd.Cells(r, 21).Value))
            If Len(rec) = 0 Then
                If NormCode(CStr(wsProd.Cells(r, 20).Value)) <> "НЕТ" Then
                    noRec = noRec & vbCrLf & prod
                End If
            ElseIf Not RecipeExists(rec) Then
                problems = problems & vbCrLf & "продукт «" & prod & "»: нет рецептуры «" & rec & "»"
            End If
        End If
    Next r

    If Len(problems) = 0 And Len(shares) = 0 And Len(noRec) = 0 Then
        MsgBox "Рецептуры в порядке. Рецептур: " & nRec & ", строк состава: " & nItem & ".", _
               vbInformation, "Рецептуры"
        Exit Sub
    End If

    If Len(problems) > 0 Then msg = "Ошибки:" & problems & vbCrLf & vbCrLf
    If Len(shares) > 0 Then msg = msg & "Сумма долей не 100%:" & shares & vbCrLf & vbCrLf
    If Len(noRec) > 0 Then msg = msg & "Продукты без рецептуры:" & noRec & vbCrLf & vbCrLf

    MsgBox msg, vbExclamation, "Рецептуры: проверка"
End Sub

' Сообщение «на 1 м.п. продукта нужно …» для формы.
Public Function RecipePreviewText(ByVal prodCode As String, ByVal matCode As String, _
        ByVal method As String, ByVal norm As Double, ByVal share As Double, _
        ByVal loss As Double) As String
    Dim q As Double
    q = RecipeRowQty(prodCode, method, norm, share, loss)
    RecipePreviewText = "На 1 м.п. продукции: " & Format$(q, "0.000") & " кг"
End Function

' Самопроверка расчёта (запускается тестом, ошибка = Err.Raise).
Public Sub RecipeSelfTest()
    Dim q As Double

    ' Терма 150×1,8: расчётная ширина 166,67, толщина 1,8, плотность 0,98
    q = RecipeMassPerMeter("ГП Терма 150х1.8")
    If Abs(q - 0.294) > 0.002 Then Err.Raise 5, , "Масса 1 м.п. Терма 150х1.8: " & q

    q = RecipeRowQty("ГП Терма 150х1.8", REC_GEOM, 0, 0, 0)
    If Abs(q - 0.294) > 0.002 Then Err.Raise 5, , "Геометрия 100%: " & q

    q = RecipeRowQty("ГП Терма 150х1.8", REC_GEOM, 0, 30, 0)
    If Abs(q - 0.0882) > 0.001 Then Err.Raise 5, , "Геометрия 30%: " & q

    ' Площадь: 12 г/м² при ширине 450 мм → 12 × 0,45 / 1000
    q = RecipeRowQty("ГП СТ 450х2.0", REC_AREA, 12, 0, 0)
    If Abs(q - 0.0054) > 0.0001 Then Err.Raise 5, , "Площадь: " & q

    ' На метр 0,5 кг + 5% потерь
    q = RecipeRowQty("ГП СТ 450х2.0", REC_METER, 0.5, 0, 5)
    If Abs(q - 0.525) > 0.0001 Then Err.Raise 5, , "Потери: " & q
End Sub
