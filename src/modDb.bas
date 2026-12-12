Option Explicit

' ============================================================
'  Подключение к MS SQL: настройки, проверка связи, обновление
' ============================================================

Private Const DB_DUMP As String = "Выгрузка БД"

' ---------- вспомогательное ----------

Private Function txt(ByVal v As Variant) As String
    If IsError(v) Then Exit Function
    If IsNull(v) Then Exit Function
    If IsEmpty(v) Then Exit Function
    txt = Trim$(CStr(v))
End Function

' ---------- лист с настройками ----------

Public Function DbSetupSheet(Optional ByVal createIfMissing As Boolean = True) As Worksheet
    Dim ws As Worksheet

    Set ws = ShByName(SH_DB)
    If ws Is Nothing Then
        If Not createIfMissing Then Exit Function
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.Name = SH_DB
    End If
    If Len(txt(ws.Range("A1").Value)) = 0 Then InitDbSheet ws
    Set DbSetupSheet = ws
End Function

Private Sub InitDbSheet(ByVal ws As Worksheet)
    ws.Range("A1").Value = "Сервер"
    ws.Range("A2").Value = "База"
    ws.Range("A3").Value = "Пользователь"
    ws.Range("A4").Value = "Пароль"
    ws.Range("A5").Value = "Вход через Windows (Да/Нет)"
    ws.Range("A6").Value = "Строка подключения целиком (если заполнена — важнее полей выше)"
    ws.Range("A7").Value = "SQL-запрос"
    ws.Range("A8").Value = "Сопоставление колонок (код;название;ед;остаток;мин;примечание)"
    ws.Range("A9").Value = "Обновлено"
    ws.Range("A11").Value = "Ожидаемый ответ: Код, Название, Ед. изм., Остаток, Мин. остаток, Примечание."
    ws.Range("A12").Value = "Порядок колонок может быть любым: сопоставление задаётся в форме «Настройки внешней БД»."
    ws.Range("A13").Value = "Пароль хранится в книге открытым текстом. Не пересылайте книгу посторонним."
    On Error Resume Next
    ws.Columns(1).ColumnWidth = 62
    ws.Columns(2).ColumnWidth = 70
    ws.Range("A1:A9").Font.Bold = True
    ws.Range("B6").WrapText = True
    ws.Range("B7").WrapText = True
    ws.Range("B9").NumberFormat = "dd.mm.yyyy hh:mm"
    On Error GoTo 0
End Sub

' Прячет лист настроек от случайных правок. Вызывается при настройке книги.
Public Sub DbEnsureUi()
    Dim ws As Worksheet
    Set ws = DbSetupSheet(True)
    If ws Is Nothing Then Exit Sub
    On Error Resume Next
    ws.Visible = xlSheetHidden
    On Error GoTo 0
End Sub

Public Sub DbReadSetup(ByRef srv As String, ByRef dbn As String, ByRef usr As String, ByRef pwd As String, _
                       ByRef trusted As Boolean, ByRef connStr As String, ByRef sql As String, ByRef mapStr As String)
    Dim ws As Worksheet
    Dim v As String

    srv = ""
    dbn = ""
    usr = ""
    pwd = ""
    connStr = ""
    sql = ""
    mapStr = ""
    trusted = False

    Set ws = DbSetupSheet(False)
    If ws Is Nothing Then Exit Sub

    srv = txt(ws.Range("B1").Value)
    dbn = txt(ws.Range("B2").Value)
    usr = txt(ws.Range("B3").Value)
    pwd = CStr(ws.Range("B4").Value)
    v = txt(ws.Range("B5").Value)
    trusted = (NormCode(v) = "ДА")
    connStr = CStr(ws.Range("B6").Value)
    sql = CStr(ws.Range("B7").Value)
    mapStr = txt(ws.Range("B8").Value)
End Sub

Public Sub DbWriteSetup(ByVal srv As String, ByVal dbn As String, ByVal usr As String, ByVal pwd As String, _
                        ByVal trusted As Boolean, ByVal connStr As String, ByVal sql As String, ByVal mapStr As String)
    Dim ws As Worksheet
    Dim prevEvents As Boolean
    Set ws = DbSetupSheet(True)
    If ws Is Nothing Then Exit Sub

    prevEvents = Application.EnableEvents
    Application.EnableEvents = False
    ws.Range("B1").Value = srv
    ws.Range("B2").Value = dbn
    ws.Range("B3").Value = usr
    ws.Range("B4").Value = pwd
    ws.Range("B5").Value = IIf(trusted, "Да", "Нет")
    ws.Range("B6").Value = connStr
    ws.Range("B7").Value = sql
    ws.Range("B8").Value = mapStr
    On Error Resume Next
    ws.Range("B9").NumberFormat = "dd.mm.yyyy hh:mm"
    On Error GoTo 0
    ws.Range("B9").Value = Now
    Application.EnableEvents = prevEvents
End Sub

' ---------- строка подключения ----------

Public Function DbBuildConn(ByVal srv As String, ByVal dbn As String, ByVal usr As String, ByVal pwd As String, _
                            ByVal trusted As Boolean) As String
    Dim s As String
    s = "Provider=SQLOLEDB;Data Source=" & Trim$(srv) & ";"
    If Len(Trim$(dbn)) > 0 Then s = s & "Initial Catalog=" & Trim$(dbn) & ";"
    If trusted Then
        s = s & "Integrated Security=SSPI;"
    Else
        s = s & "User ID=" & Trim$(usr) & ";Password=" & pwd & ";"
    End If
    DbBuildConn = s
End Function

' ---------- соединение и запрос ----------

Public Function DbConnect(ByVal connStr As String, ByRef errMsg As String) As Object
    Dim cn As Object
    On Error GoTo Failed

    Set cn = CreateObject("ADODB.Connection")
    cn.ConnectionTimeout = 12
    cn.CommandTimeout = 120
    cn.Open connStr
    Set DbConnect = cn
    Exit Function

Failed:
    errMsg = Err.Description
    On Error Resume Next
    If Not cn Is Nothing Then cn.Close
    Set cn = Nothing
End Function

' Если драйвер SQLOLEDB не установлен, пробуем MSOLEDBSQL.
Private Function DbConnectAuto(ByVal connStr As String, ByRef errMsg As String) As Object
    Dim cn As Object, e2 As String
    Set cn = DbConnect(connStr, errMsg)
    If Not cn Is Nothing Then
        Set DbConnectAuto = cn
        Exit Function
    End If
    If InStr(1, connStr, "SQLOLEDB", vbTextCompare) > 0 Then
        Set cn = DbConnect(Replace(connStr, "SQLOLEDB", "MSOLEDBSQL", 1, 1, vbTextCompare), e2)
        If Not cn Is Nothing Then
            Set DbConnectAuto = cn
            errMsg = ""
            Exit Function
        End If
        If Len(e2) > 0 Then errMsg = errMsg & " | " & e2
    End If
End Function

Public Function DbTestConnection(ByVal connStr As String, ByRef errMsg As String) As Boolean
    Dim cn As Object
    Set cn = DbConnectAuto(connStr, errMsg)
    If cn Is Nothing Then Exit Function
    cn.Close
    DbTestConnection = True
End Function

' Выполняет запрос и возвращает уже выгруженный набор строк (связь закрывается).
Public Function DbFetch(ByVal connStr As String, ByVal sql As String, ByRef errMsg As String) As Object
    Dim cn As Object, rs As Object
    Set cn = DbConnectAuto(connStr, errMsg)
    If cn Is Nothing Then Exit Function

    On Error GoTo Failed
    Set rs = CreateObject("ADODB.Recordset")
    rs.CursorLocation = 3
    rs.Open sql, cn, 3, 1
    ' Отсоединяем набор от соединения: иначе после cn.Close все поля становятся
    ' недоступны (ошибка 3704 «операция не допускается, если объект закрыт»).
    Set rs.ActiveConnection = Nothing
    cn.Close
    Set DbFetch = rs
    Exit Function

Failed:
    errMsg = Err.Description
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    cn.Close
End Function

' ---------- значение колонки по её номеру (1..N) ----------

Public Function DbFieldValue(ByVal rs As Object, ByVal colNum As Long) As Variant
    If rs Is Nothing Then Exit Function
    If colNum < 1 Or colNum > rs.Fields.Count Then Exit Function
    DbFieldValue = rs.Fields(colNum - 1).Value
End Function

Public Function DbFieldText(ByVal rs As Object, ByVal colNum As Long) As String
    Dim v As Variant
    v = DbFieldValue(rs, colNum)
    If IsNull(v) Then Exit Function
    If IsError(v) Then Exit Function
    DbFieldText = Trim$(CStr(v))
End Function

' ---------- сопоставление колонок ----------
' Строка вида "1;2;3;4;5;6": номер колонки ответа для полей
' код; название; ед. изм.; остаток; мин. остаток; примечание. 0 — не использовать.

Public Function DbParseMap(ByVal s As String) As Long()
    Dim a() As Long, parts() As String, i As Long
    ReDim a(1 To 6)
    parts = Split(s, ";")
    For i = 1 To 6
        a(i) = 0
        If (i - 1) <= UBound(parts) Then
            If IsNumeric(Trim$(parts(i - 1))) Then a(i) = CLng(Trim$(parts(i - 1)))
        End If
    Next i
    DbParseMap = a
End Function

Public Function DbMapToString(a() As Long) As String
    DbMapToString = CStr(a(1)) & ";" & CStr(a(2)) & ";" & CStr(a(3)) & ";" & _
                    CStr(a(4)) & ";" & CStr(a(5)) & ";" & CStr(a(6))
End Function

' Подбирает сопоставление по названиям колонок ответа.
' Нужна, когда в книге ещё ничего не настроено: иначе ответ с 3 колонками
' разложился бы неверно (например, вес попал бы в «Ед. изм.»).
Public Function DbGuessMap(ByVal rs As Object) As String
    Dim a(1 To 6) As Long
    Dim i As Long, n As Long, nm As String

    n = rs.Fields.Count
    For i = 0 To n - 1
        nm = LCase$(CStr(rs.Fields(i).Name))
        If a(1) = 0 And (InStr(nm, "код") > 0 Or InStr(nm, "code") > 0 Or _
                         InStr(nm, "артикул") > 0 Or InStr(nm, "id") > 0) Then
            a(1) = i + 1
        ElseIf a(2) = 0 And (InStr(nm, "наимен") > 0 Or InStr(nm, "назван") > 0 Or _
                             InStr(nm, "name") > 0 Or InStr(nm, "сырь") > 0) Then
            a(2) = i + 1
        ElseIf a(3) = 0 And (InStr(nm, "ед") > 0 And InStr(nm, "изм") > 0 Or _
                             InStr(nm, "unit") > 0) Then
            a(3) = i + 1
        ElseIf a(5) = 0 And (InStr(nm, "мин") > 0 Or InStr(nm, "min") > 0) Then
            a(5) = i + 1
        ElseIf a(6) = 0 And (InStr(nm, "примеч") > 0 Or InStr(nm, "коммент") > 0 Or _
                             InStr(nm, "note") > 0) Then
            a(6) = i + 1
        ElseIf a(4) = 0 And (InStr(nm, "остат") > 0 Or InStr(nm, "вес") > 0 Or _
                             InStr(nm, "кол") > 0 Or InStr(nm, "qty") > 0 Or _
                             InStr(nm, "amount") > 0 Or InStr(nm, "сумм") > 0) Then
            a(4) = i + 1
        End If
    Next i

    DbGuessMap = DbMapToString(a)
End Function

' ---------- поиск строки сырья по коду ----------

Public Function FindMaterialRow(ByVal ws As Worksheet, ByVal code As String) As Long
    Dim r As Long, last As Long
    If ws Is Nothing Then Exit Function
    last = LastRowOf(ws, 1)
    For r = 4 To last
        If NormCode(CStr(ws.Cells(r, 1).Value)) = NormCode(code) Then
            FindMaterialRow = r
            Exit Function
        End If
    Next r
End Function

' ---------- обновление листа «Сырьё» из базы ----------

Public Function DbUpdateStock(ByVal connStr As String, ByVal sql As String, ByVal mapStr As String, _
        ByRef nUpd As Long, ByRef nAdd As Long, ByRef nSkip As Long, ByRef errMsg As String) As Boolean
    Dim rs As Object

    nUpd = 0
    nAdd = 0
    nSkip = 0
    errMsg = ""

    If Len(Trim$(connStr)) = 0 Then
        errMsg = "Не заданы настройки подключения."
        Exit Function
    End If
    If Len(Trim$(sql)) = 0 Then
        errMsg = "Не задан SQL-запрос."
        Exit Function
    End If

    Set rs = DbFetch(connStr, sql, errMsg)
    If rs Is Nothing Then
        If Len(errMsg) = 0 Then errMsg = "Запрос не выполнен."
        Exit Function
    End If
    If rs.EOF Then
        rs.Close
        errMsg = "Запрос вернул 0 строк — обновлять нечего."
        Exit Function
    End If

    DbUpdateStock = DbApplyRs(rs, mapStr, nUpd, nAdd, nSkip, errMsg)
    On Error Resume Next
    rs.Close
End Function

' Раскладывает строки ответа по листу «Сырьё»: код есть — обновляем, кода нет — добавляем.
Public Function DbApplyRs(ByVal rs As Object, ByVal mapStr As String, _
        ByRef nUpd As Long, ByRef nAdd As Long, ByRef nSkip As Long, ByRef errMsg As String) As Boolean
    Dim ws As Worksheet
    Dim mp() As Long
    Dim r As Long, rr As Long
    Dim code As String
    Dim prevEvents As Boolean, prevScreen As Boolean

    nUpd = 0
    nAdd = 0
    nSkip = 0

    mp = DbParseMap(mapStr)
    If mp(1) = 0 Then
        ' Сопоставление не задано — подбираем по названиям колонок.
        mp = DbParseMap(DbGuessMap(rs))
    End If
    If mp(1) = 0 Then
        errMsg = "Не удалось определить, где в ответе код сырья. Откройте «Настройки внешней БД»," & vbCrLf & _
                 "нажмите «Выполнить запрос» и укажите колонки вручную."
        Exit Function
    End If

    Set ws = ShByName(SH_MAT)
    If ws Is Nothing Then
        errMsg = "Не найден лист «" & SH_MAT & "»."
        Exit Function
    End If

    If rs.Fields.Count < mp(1) Then
        errMsg = "В ответе меньше колонок, чем указано в сопоставлении."
        Exit Function
    End If

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    On Error GoTo Failed

    rs.MoveFirst
    Do Until rs.EOF
        code = UCase$(DbFieldText(rs, mp(1)))
        If Len(code) = 0 Then
            nSkip = nSkip + 1
        Else
            rr = FindMaterialRow(ws, code)
            If rr = 0 Then
                rr = LastRowOf(ws, 1) + 1
                If rr < 4 Then rr = 4
                ws.Cells(rr, 1).Value = code
                nAdd = nAdd + 1
            Else
                nUpd = nUpd + 1
            End If

            If mp(2) > 0 Then
                If Len(DbFieldText(rs, mp(2))) > 0 Then ws.Cells(rr, 2).Value = DbFieldText(rs, mp(2))
            End If
            If mp(3) > 0 Then
                If Len(DbFieldText(rs, mp(3))) > 0 Then ws.Cells(rr, 3).Value = DbFieldText(rs, mp(3))
            End If
            If mp(4) > 0 Then ws.Cells(rr, 4).Value = AsDbl(DbFieldValue(rs, mp(4)), 0)
            If mp(5) > 0 Then ws.Cells(rr, 5).Value = AsDbl(DbFieldValue(rs, mp(5)), 0)
            If mp(6) > 0 Then ws.Cells(rr, 7).Value = DbFieldText(rs, mp(6))
            If Len(Trim$(CStr(ws.Cells(rr, 6).Value))) = 0 Then ws.Cells(rr, 6).Value = "Да"
        End If
        rs.MoveNext
    Loop

    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    DbApplyRs = True
    Exit Function

Failed:
    errMsg = "Ошибка при записи на лист: " & Err.Description
    On Error Resume Next
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
End Function

' ---------- выгрузка ответа на отдельный лист ----------

Public Function DbDumpToSheet(ByVal connStr As String, ByVal sql As String, ByRef errMsg As String) As Long
    Dim rs As Object, ws As Worksheet
    Dim i As Long, r As Long, c As Long
    Dim cn As Long
    Dim prevEvents As Boolean, prevScreen As Boolean

    DbDumpToSheet = -1

    Set rs = DbFetch(connStr, sql, errMsg)
    If rs Is Nothing Then
        If Len(errMsg) = 0 Then errMsg = "Запрос не выполнен."
        Exit Function
    End If

    Set ws = ShByName(DB_DUMP)
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.Name = DB_DUMP
    End If

    prevScreen = Application.ScreenUpdating
    prevEvents = Application.EnableEvents
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    On Error GoTo Failed

    ws.Cells.Clear

    cn = rs.Fields.Count
    For i = 0 To cn - 1
        ws.Cells(1, i + 1).Value = CStr(rs.Fields(i).Name)
    Next i
    ws.Range(ws.Cells(1, 1), ws.Cells(1, cn)).Font.Bold = True

    r = 1
    If Not rs.EOF Then rs.MoveFirst
    Do Until rs.EOF
        r = r + 1
        If r > 60000 Then Exit Do
        For c = 0 To cn - 1
            ws.Cells(r, c + 1).Value = DbFieldValue(rs, c + 1)
        Next c
        rs.MoveNext
    Loop

    ws.Columns.AutoFit
    If ws.Columns(1).ColumnWidth > 40 Then ws.Columns(1).ColumnWidth = 40
    ws.Activate
    ws.Cells(1, 1).Select

    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    DbDumpToSheet = r - 1
    On Error Resume Next
    rs.Close
    Exit Function

Failed:
    errMsg = "Ошибка при выгрузке на лист: " & Err.Description
    On Error Resume Next
    Application.EnableEvents = prevEvents
    Application.ScreenUpdating = prevScreen
    rs.Close
End Function

' ---------- статус на листе «Сырьё» ----------

Public Sub DbStatus(ByVal txt As String, Optional ByVal ok As Boolean = True)
    Dim ws As Worksheet
    Dim prevEvents As Boolean
    Set ws = ShByName(SH_MAT)
    If ws Is Nothing Then Exit Sub
    prevEvents = Application.EnableEvents
    Application.EnableEvents = False
    With ws.Range("Q1")
        .Value = txt
        .Font.Size = 9
        .Font.Bold = True
        .Font.Color = IIf(ok, RGB(0, 110, 0), RGB(170, 0, 0))
    End With
    Application.EnableEvents = prevEvents
End Sub

' ---------- точки входа для кнопок ----------

Public Sub ShowDbSettings()
    frmDbSettings.Show
End Sub

Public Sub RefreshStockFromDb()
    Dim srv As String, dbn As String, usr As String, pwd As String
    Dim connStr As String, sql As String, mapStr As String
    Dim trusted As Boolean, errMsg As String
    Dim nUpd As Long, nAdd As Long, nSkip As Long

    DbReadSetup srv, dbn, usr, pwd, trusted, connStr, sql, mapStr
    If Len(connStr) = 0 Then connStr = DbBuildConn(srv, dbn, usr, pwd, trusted)

    If Len(Trim$(srv)) = 0 And Len(Trim$(connStr)) = 0 Then
        MsgBox "Сначала настройте подключение: кнопка «Настройки внешней БД».", vbExclamation, "Склад сырья"
        Exit Sub
    End If
    If Len(Trim$(sql)) = 0 Then
        MsgBox "Не сохранён SQL-запрос. Откройте «Настройки внешней БД».", vbExclamation, "Склад сырья"
        Exit Sub
    End If

    If Not DbUpdateStock(connStr, sql, mapStr, nUpd, nAdd, nSkip, errMsg) Then
        DbStatus "База: ошибка — " & errMsg, False
        MsgBox "Не удалось обновить склад." & vbCrLf & errMsg, vbExclamation, "Склад сырья"
        Exit Sub
    End If

    PaintMaterials
    DbStatus "Обновлено из базы: " & Format$(Now, "dd.mm.yyyy hh:nn") & _
             " (изменено " & nUpd & ", добавлено " & nAdd & ", пропущено " & nSkip & ")"
    MsgBox "Склад обновлён из базы." & vbCrLf & _
           "Изменено: " & nUpd & vbCrLf & "Добавлено: " & nAdd & vbCrLf & "Пропущено: " & nSkip, _
           vbInformation, "Склад сырья"
End Sub

' ---------- самопроверка без подключения к сети ----------

Public Sub DbSelfTest()
    Dim a() As Long
    Dim s As String

    a = DbParseMap("1;2;0;4;5;6")
    If a(1) <> 1 Then Err.Raise 5, , "DbParseMap: код"
    If a(3) <> 0 Then Err.Raise 5, , "DbParseMap: ноль"
    If a(6) <> 6 Then Err.Raise 5, , "DbParseMap: примечание"

    s = DbMapToString(a)
    If s <> "1;2;0;4;5;6" Then Err.Raise 5, , "DbMapToString"

    s = DbBuildConn("SRV", "DB", "U", "P", False)
    If InStr(s, "Data Source=SRV") = 0 Then Err.Raise 5, , "DbBuildConn: сервер"
    If InStr(s, "Password=P") = 0 Then Err.Raise 5, , "DbBuildConn: пароль"

    s = DbBuildConn("SRV", "DB", "", "", True)
    If InStr(s, "Integrated Security=SSPI") = 0 Then Err.Raise 5, , "DbBuildConn: Windows-вход"
End Sub

