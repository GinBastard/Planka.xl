Option Explicit

Private WithEvents mTest As MSForms.CommandButton
Private WithEvents mRun As MSForms.CommandButton
Private WithEvents mDump As MSForms.CommandButton
Private WithEvents mUpd As MSForms.CommandButton
Private WithEvents mSave As MSForms.CommandButton
Private WithEvents mClose As MSForms.CommandButton

Private mSrv As MSForms.TextBox
Private mDb As MSForms.TextBox
Private mUsr As MSForms.TextBox
Private mPwd As MSForms.TextBox
Private mTrusted As MSForms.CheckBox
Private mConn As MSForms.TextBox
Private mSql As MSForms.TextBox
Private mPreview As MSForms.TextBox

Private mCbCode As MSForms.ComboBox
Private mCbName As MSForms.ComboBox
Private mCbUnit As MSForms.ComboBox
Private mCbQty As MSForms.ComboBox
Private mCbMin As MSForms.ComboBox
Private mCbNote As MSForms.ComboBox

Private mFields As Long
Private mSavedMap As String

Private Sub UserForm_Initialize()
    Dim srv As String, dbn As String, usr As String, pwd As String
    Dim trusted As Boolean, connStr As String, sql As String, mapStr As String

    Me.Caption = "Подключение к базе (MS SQL)"
    Me.Width = 566
    Me.Height = 500

    DbReadSetup srv, dbn, usr, pwd, trusted, connStr, sql, mapStr
    mSavedMap = mapStr
    mFields = 0

    MakeLabel "Сервер", 8, 6, 60
    Set mSrv = MakeText("tbServer", 8, 20, 168)
    MakeLabel "База", 184, 6, 60
    Set mDb = MakeText("tbDatabase", 184, 20, 128)
    MakeLabel "Пользователь", 320, 6, 90
    Set mUsr = MakeText("tbUser", 320, 20, 98)
    MakeLabel "Пароль", 426, 6, 60
    Set mPwd = MakeText("tbPassword", 426, 20, 100)
    mPwd.PasswordChar = "*"

    Set mTrusted = Me.Controls.Add("Forms.CheckBox.1", "chkTrusted", True)
    mTrusted.Left = 8
    mTrusted.Top = 42
    mTrusted.Width = 280
    mTrusted.Height = 16
    mTrusted.Font.Size = 8
    mTrusted.Caption = "Вход через Windows (логин и пароль не нужны)"

    MakeLabel "Готовая строка подключения (если заполнена — используется вместо полей выше)", 8, 62, 430
    Set mConn = MakeText("tbConn", 8, 76, 526)

    MakeLabel "SQL-запрос (свой, для любого сервера)", 8, 100, 260
    Set mSql = MakeArea("tbSql", 8, 114, 526, 62)

    MakeLabel "Ожидаемый ответ: Код, Название, Ед. изм., Остаток, Мин. остаток, Примечание." & _
              " Порядок колонок может быть любым — сопоставьте их ниже.", 8, 180, 526

    Set mTest = MakeButton("btnTest", "Проверить связь", 8, 198, 118)
    Set mRun = MakeButton("btnRunQuery", "Выполнить запрос", 132, 198, 128)
    Set mDump = MakeButton("btnDump", "Выгрузить на лист", 266, 198, 128)
    Set mUpd = MakeButton("btnUpdate", "Обновить склад", 400, 198, 134)

    MakeLabel "Ответ запроса (первые строки):", 8, 228, 260
    Set mPreview = MakeArea("txtPreview", 8, 242, 526, 84)
    mPreview.Locked = True
    mPreview.BackColor = RGB(245, 245, 245)

    MakeLabel "Сопоставление колонок — что из ответа куда:", 8, 334, 300

    MakeLabel "Код", 8, 350, 34
    Set mCbCode = MakeCombo("cboCode", 44, 348, 108)
    MakeLabel "Название", 160, 350, 58
    Set mCbName = MakeCombo("cboName", 218, 348, 132)
    MakeLabel "Ед. изм.", 358, 350, 46
    Set mCbUnit = MakeCombo("cboUnit", 406, 348, 128)

    MakeLabel "Остаток", 8, 374, 50
    Set mCbQty = MakeCombo("cboQty", 60, 372, 92)
    MakeLabel "Мин. остаток", 160, 374, 76
    Set mCbMin = MakeCombo("cboMin", 238, 372, 100)
    MakeLabel "Примечание", 346, 374, 72
    Set mCbNote = MakeCombo("cboNote", 418, 372, 116)

    Set mSave = MakeButton("btnSave", "Сохранить", 8, 400, 110)
    Set mClose = MakeButton("btnClose", "Закрыть", 126, 400, 90)

    mSrv.Text = srv
    mDb.Text = dbn
    mUsr.Text = usr
    mPwd.Text = pwd
    mTrusted.Value = trusted
    mConn.Text = connStr
    mSql.Text = sql
    mPreview.Text = "Нажмите «Выполнить запрос», чтобы увидеть ответ и сопоставить колонки."

    If Len(Trim$(mapStr)) > 0 Then
        mPreview.Text = mPreview.Text & vbCrLf & "Сохранённое сопоставление: " & mapStr
    End If
End Sub

' ---------- сбор данных формы ----------

Private Function BuildConn() As String
    If Len(Trim$(mConn.Text)) > 0 Then
        BuildConn = Trim$(mConn.Text)
    Else
        BuildConn = DbBuildConn(mSrv.Text, mDb.Text, mUsr.Text, mPwd.Text, (mTrusted.Value = True))
    End If
End Function

Private Function SelCol(ByVal cbo As MSForms.ComboBox) As Long
    If cbo.ListIndex < 1 Then
        SelCol = 0
    Else
        SelCol = cbo.ListIndex
    End If
End Function

Private Function CollectMap() As String
    Dim a(1 To 6) As Long
    If mFields = 0 Then
        CollectMap = mSavedMap
        Exit Function
    End If
    a(1) = SelCol(mCbCode)
    a(2) = SelCol(mCbName)
    a(3) = SelCol(mCbUnit)
    a(4) = SelCol(mCbQty)
    a(5) = SelCol(mCbMin)
    a(6) = SelCol(mCbNote)
    CollectMap = DbMapToString(a)
End Function

Private Sub SaveFields()
    DbWriteSetup mSrv.Text, mDb.Text, mUsr.Text, mPwd.Text, (mTrusted.Value = True), _
                 mConn.Text, mSql.Text, CollectMap()
    mSavedMap = CollectMap()
End Sub

' ---------- кнопки ----------

Private Sub mTest_Click()
    Dim errMsg As String
    Dim connStr As String

    connStr = BuildConn()
    If Len(Trim$(connStr)) = 0 Then
        MsgBox "Укажите сервер или готовую строку подключения.", vbExclamation, "База"
        Exit Sub
    End If

    SaveFields
    If DbTestConnection(connStr, errMsg) Then
        DbStatus "База: связь есть (" & Format$(Now, "dd.mm.yyyy hh:nn") & ")"
        MsgBox "Связь с базой есть.", vbInformation, "База"
    Else
        DbStatus "База: не удалось подключиться — " & errMsg, False
        MsgBox "Не удалось подключиться." & vbCrLf & vbCrLf & errMsg, vbExclamation, "База"
    End If
End Sub

Private Sub mRun_Click()
    Dim errMsg As String, sql As String
    Dim rs As Object

    sql = Trim$(mSql.Text)
    If Len(sql) = 0 Then
        MsgBox "Вставьте SQL-запрос.", vbExclamation, "База"
        Exit Sub
    End If

    Set rs = DbFetch(BuildConn(), sql, errMsg)
    If rs Is Nothing Then
        DbStatus "База: ошибка запроса — " & errMsg, False
        MsgBox "Запрос не выполнен." & vbCrLf & vbCrLf & errMsg, vbExclamation, "База"
        Exit Sub
    End If

    mFields = rs.Fields.Count
    ShowPreview rs
    FillMapCombos rs, IIf(mFields > 0, PickMap(rs), mSavedMap)
    SaveFields
    DbStatus "База: запрос выполнен (" & Format$(Now, "dd.mm.yyyy hh:nn") & ")"
End Sub

' Сохранённое сопоставление, если оно подходит к числу колонок ответа.
' Если сопоставление не задано — угадываем по названиям колонок,
' и только в крайнем случае берём колонки по порядку.
Private Function PickMap(ByVal rs As Object) As String
    Dim a() As Long, i As Long, s As String
    a = DbParseMap(mSavedMap)
    If a(1) = 0 Then
        s = DbGuessMap(rs)
        a = DbParseMap(s)
        If a(1) = 0 Then
            For i = 1 To 6
                If i <= mFields Then a(i) = i Else a(i) = 0
            Next i
        End If
    End If
    s = DbMapToString(a)
    PickMap = s
End Function

Private Sub mDump_Click()
    Dim errMsg As String, sql As String
    Dim n As Long

    sql = Trim$(mSql.Text)
    If Len(sql) = 0 Then
        MsgBox "Вставьте SQL-запрос.", vbExclamation, "База"
        Exit Sub
    End If

    n = DbDumpToSheet(BuildConn(), sql, errMsg)
    If n < 0 Then
        DbStatus "База: ошибка выгрузки — " & errMsg, False
        MsgBox "Не удалось выгрузить." & vbCrLf & vbCrLf & errMsg, vbExclamation, "База"
        Exit Sub
    End If

    SaveFields
    MsgBox "Выгружено строк: " & n & vbCrLf & "Лист: «Выгрузка БД».", vbInformation, "База"
End Sub

Private Sub mUpd_Click()
    Dim errMsg As String, sql As String, mapStr As String
    Dim nUpd As Long, nAdd As Long, nSkip As Long

    sql = Trim$(mSql.Text)
    If Len(sql) = 0 Then
        MsgBox "Вставьте SQL-запрос.", vbExclamation, "База"
        Exit Sub
    End If

    mapStr = CollectMap()
    Dim mp() As Long
    mp = DbParseMap(mapStr)
    If mp(1) = 0 Then
        MsgBox "Сначала выполните запрос и укажите, где колонка с кодом сырья.", vbExclamation, "База"
        Exit Sub
    End If

    If Not DbUpdateStock(BuildConn(), sql, mapStr, nUpd, nAdd, nSkip, errMsg) Then
        DbStatus "База: ошибка обновления — " & errMsg, False
        MsgBox "Склад не обновлён." & vbCrLf & vbCrLf & errMsg, vbExclamation, "База"
        Exit Sub
    End If

    SaveFields
    PaintMaterials
    DbStatus "Обновлено из базы: " & Format$(Now, "dd.mm.yyyy hh:nn") & _
             " (изменено " & nUpd & ", добавлено " & nAdd & ", пропущено " & nSkip & ")"
    MsgBox "Склад обновлён." & vbCrLf & _
           "Изменено: " & nUpd & vbCrLf & "Добавлено: " & nAdd & vbCrLf & "Пропущено: " & nSkip, _
           vbInformation, "База"
End Sub

Private Sub mSave_Click()
    SaveFields
    MsgBox "Настройки сохранены в книге.", vbInformation, "База"
End Sub

Private Sub mClose_Click()
    Unload Me
End Sub

' ---------- наполнение предпросмотра и сопоставления ----------

Private Sub ShowPreview(ByVal rs As Object)
    Dim s As String, i As Long, n As Long

    For i = 0 To rs.Fields.Count - 1
        s = s & CStr(i + 1) & ": " & CStr(rs.Fields(i).Name)
        If i < rs.Fields.Count - 1 Then s = s & " | "
    Next i
    s = s & vbCrLf & "----------" & vbCrLf

    n = 0
    If Not rs.EOF Then rs.MoveFirst
    Do Until rs.EOF Or n >= 6
        For i = 0 To rs.Fields.Count - 1
            s = s & CellText(DbFieldValue(rs, i + 1))
            If i < rs.Fields.Count - 1 Then s = s & " | "
        Next i
        s = s & vbCrLf
        n = n + 1
        rs.MoveNext
    Loop
    If Not rs.EOF Then rs.MoveFirst

    mPreview.Text = s & vbCrLf & "Всего колонок: " & rs.Fields.Count
End Sub

Private Function CellText(ByVal v As Variant) As String
    If IsNull(v) Then
        CellText = "NULL"
    ElseIf IsError(v) Then
        CellText = "?"
    Else
        CellText = CStr(v)
    End If
End Function

Private Sub FillMapCombos(ByVal rs As Object, ByVal mapStr As String)
    Dim cbs(1 To 6) As MSForms.ComboBox
    Dim mp() As Long
    Dim i As Long, k As Long

    Set cbs(1) = mCbCode
    Set cbs(2) = mCbName
    Set cbs(3) = mCbUnit
    Set cbs(4) = mCbQty
    Set cbs(5) = mCbMin
    Set cbs(6) = mCbNote

    mp = DbParseMap(mapStr)

    For k = 1 To 6
        cbs(k).Clear
        cbs(k).AddItem "(не использовать)"
        For i = 0 To rs.Fields.Count - 1
            cbs(k).AddItem CStr(i + 1) & ". " & CStr(rs.Fields(i).Name)
        Next i
        If mp(k) >= 1 And mp(k) <= rs.Fields.Count Then
            cbs(k).ListIndex = mp(k)
        Else
            cbs(k).ListIndex = 0
        End If
    Next k
End Sub

' ---------- мелкие конструкторы ----------

Private Sub MakeLabel(ByVal cap As String, ByVal l As Double, ByVal t As Double, ByVal w As Double)
    Dim c As Object
    Set c = Me.Controls.Add("Forms.Label.1", "lbl" & CStr(Me.Controls.Count + 1), True)
    c.Caption = cap
    c.Left = l
    c.Top = t
    c.Width = w
    c.Height = 12
    c.Font.Size = 8
End Sub

Private Function MakeText(ByVal nm As String, ByVal l As Double, ByVal t As Double, ByVal w As Double) As MSForms.TextBox
    Dim c As MSForms.TextBox
    Set c = Me.Controls.Add("Forms.TextBox.1", nm, True)
    c.Left = l
    c.Top = t
    c.Width = w
    c.Height = 16
    c.Font.Size = 9
    Set MakeText = c
End Function

Private Function MakeArea(ByVal nm As String, ByVal l As Double, ByVal t As Double, ByVal w As Double, ByVal h As Double) As MSForms.TextBox
    Dim c As MSForms.TextBox
    Set c = Me.Controls.Add("Forms.TextBox.1", nm, True)
    c.Left = l
    c.Top = t
    c.Width = w
    c.Height = h
    c.Font.Size = 9
    c.MultiLine = True
    c.WordWrap = True
    c.ScrollBars = 3
    c.EnterKeyBehavior = True
    Set MakeArea = c
End Function

Private Function MakeCombo(ByVal nm As String, ByVal l As Double, ByVal t As Double, ByVal w As Double) As MSForms.ComboBox
    Dim c As MSForms.ComboBox
    Set c = Me.Controls.Add("Forms.ComboBox.1", nm, True)
    c.Left = l
    c.Top = t
    c.Width = w
    c.Height = 16
    c.Style = 2
    c.Font.Size = 8
    Set MakeCombo = c
End Function

Private Function MakeButton(ByVal nm As String, ByVal cap As String, ByVal l As Double, ByVal t As Double, ByVal w As Double) As MSForms.CommandButton
    Dim c As MSForms.CommandButton
    Set c = Me.Controls.Add("Forms.CommandButton.1", nm, True)
    c.Caption = cap
    c.Left = l
    c.Top = t
    c.Width = w
    c.Height = 22
    c.Font.Size = 9
    Set MakeButton = c
End Function

