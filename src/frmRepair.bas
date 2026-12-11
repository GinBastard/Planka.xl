Option Explicit

' Общая форма ремонта линии. Открывается из контекстного меню Ганта.
' gRepairEditRow = 0 - новый ремонт, >= 4 - правка строки листа «Процессы».

Private mEditRow As Long
Private mCommentOnly As Boolean

Private WithEvents btnOk As MSForms.CommandButton
Private WithEvents btnCancel As MSForms.CommandButton
Private cboLine As MSForms.ComboBox
Private tbStart As MSForms.TextBox
Private cboHours As MSForms.ComboBox
Private tbNote As MSForms.TextBox
Private lblNote As MSForms.Label

Private Sub UserForm_Initialize()
    On Error GoTo EH
    mEditRow = gRepairEditRow
    If mEditRow >= 4 Then
        Me.Caption = "Изменение ремонта"
    Else
        Me.Caption = "Ремонт линии"
    End If
    BuildControls
    FillLines
    FillHours
    If mEditRow >= 4 Then
        FillFromRow mEditRow
        If IsProcessLockedByCompletion(ShByName(SH_PROC), mEditRow, False) Then LockToNote
    Else
        SelectLine Trim$(gGanttLineCode)
        tbStart.Text = Format$(DefaultStart(), "dd.mm.yyyy hh:nn")
        cboHours.Text = "6"
    End If
    Exit Sub
EH:
    MsgBox "Ошибка формы ремонта: " & Err.Description, vbExclamation, "Ремонт"
End Sub

Private Sub BuildControls()
    Me.Width = 372
    Me.Height = 304

    AddLabel "Линия", 12, 15, 64
    Set cboLine = Me.Controls.Add("Forms.ComboBox.1", "cboLine", True)
    With cboLine
        .Left = 80
        .Top = 11
        .Width = 262
        .Height = 18
        .Style = 2
    End With

    AddLabel "Начало ремонта", 12, 45, 64
    Set tbStart = Me.Controls.Add("Forms.TextBox.1", "tbStart", True)
    With tbStart
        .Left = 80
        .Top = 41
        .Width = 262
        .Height = 18
    End With

    AddLabel "Длительность", 12, 75, 64
    Set cboHours = Me.Controls.Add("Forms.ComboBox.1", "cboHours", True)
    With cboHours
        .Left = 80
        .Top = 71
        .Width = 70
        .Height = 18
    End With
    AddLabel "часов (1-72; можно 1,5)", 156, 75, 190

    Set lblNote = AddLabel("Примечание", 12, 105, 200)
    Set tbNote = Me.Controls.Add("Forms.TextBox.1", "tbNote", True)
    With tbNote
        .Left = 12
        .Top = 123
        .Width = 330
        .Height = 88
        .MultiLine = True
        .WordWrap = True
        .ScrollBars = 2
    End With

    Set btnOk = Me.Controls.Add("Forms.CommandButton.1", "btnOk", True)
    With btnOk
        .Left = 140
        .Top = 224
        .Width = 92
        .Height = 26
        .Caption = "Сохранить"
        .Default = True
    End With
    Set btnCancel = Me.Controls.Add("Forms.CommandButton.1", "btnCancel", True)
    With btnCancel
        .Left = 244
        .Top = 224
        .Width = 92
        .Height = 26
        .Caption = "Отмена"
        .Cancel = True
    End With
End Sub

Private Function AddLabel(ByVal cap As String, ByVal l As Single, ByVal t As Single, _
        ByVal w As Single) As Object
    Dim c As Object
    Set c = Me.Controls.Add("Forms.Label.1", "lbl" & CStr(Me.Controls.Count + 1), True)
    c.Caption = cap
    c.Left = l
    c.Top = t
    c.Width = w
    c.Height = 14
    c.Font.Size = 9
    Set AddLabel = c
End Function

Private Sub FillLines()
    Dim ws As Worksheet, r As Long, last As Long, code As String
    Set ws = ShByName(SH_LINES)
    If ws Is Nothing Then Exit Sub
    last = LastRowOf(ws, 1)
    For r = 4 To last
        code = Trim$(CStr(ws.Cells(r, 1).Value))
        If Len(code) > 0 Then cboLine.AddItem code
    Next r
End Sub

Private Sub FillHours()
    Dim i As Long
    cboHours.AddItem "1"
    For i = 6 To 72 Step 6
        cboHours.AddItem CStr(i)
    Next i
End Sub

Private Sub SelectLine(ByVal code As String)
    Dim i As Long
    If Len(code) = 0 Then
        If cboLine.ListCount > 0 Then cboLine.ListIndex = 0
        Exit Sub
    End If
    For i = 0 To cboLine.ListCount - 1
        If StrComp(CStr(cboLine.List(i)), code, vbTextCompare) = 0 Then
            cboLine.ListIndex = i
            Exit Sub
        End If
    Next i
    cboLine.AddItem code
    cboLine.ListIndex = cboLine.ListCount - 1
End Sub

' Часы строкой без хвостовой запятой: Format$("0.##") в русской локали даёт "1,".
Private Function HoursText(ByVal mins As Double) As String
    HoursText = CStr(Round(mins / 60#, 2))
End Function
Private Sub FillFromRow(ByVal r As Long)
    Dim ws As Worksheet, mins As Double
    Set ws = ShByName(SH_PROC)
    If ws Is Nothing Then Exit Sub
    SelectLine Trim$(CStr(ws.Cells(r, 4).Value))
    If IsDate(ws.Cells(r, 8).Value) Then
        tbStart.Text = Format$(CDate(ws.Cells(r, 8).Value), "dd.mm.yyyy hh:nn")
    End If
    mins = AsDbl(ws.Cells(r, 22).Value)
    If mins > 0 Then cboHours.Text = HoursText(mins)
    tbNote.Text = Trim$(CStr(ws.Cells(r, 13).Value))
End Sub

Private Function DefaultStart() As Date
    If gGanttStart > 0 Then
        DefaultStart = gGanttStart
    Else
        DefaultStart = CDate(Int(Now) + TimeSerial(Hour(Now), 0, 0))
    End If
End Function

Private Sub LockToNote()
    mCommentOnly = True
    On Error Resume Next
    cboLine.Enabled = False
    tbStart.Enabled = False
    cboHours.Enabled = False
    On Error GoTo 0
    Me.Caption = "Завершённый ремонт: только примечание"
    btnOk.Caption = "Сохранить примечание"
End Sub

Private Sub btnOk_Click()
    On Error GoTo EH
    Dim code As String, dt As Date, hours As Double, mins As Long, note As String
    note = Trim$(tbNote.Text)

    If mCommentOnly Then
        ShByName(SH_PROC).Cells(mEditRow, 13).Value = note
        RunAll
        Unload Me
        Exit Sub
    End If

    code = Trim$(CStr(cboLine.Text))
    If Len(code) = 0 Then
        MsgBox "Выберите линию.", vbExclamation, "Ремонт"
        Exit Sub
    End If
    If Not IsDate(Trim$(tbStart.Text)) Then
        MsgBox "Не удалось разобрать дату и время: " & tbStart.Text, vbExclamation, "Ремонт"
        Exit Sub
    End If
    dt = CDate(Trim$(tbStart.Text))
    If Not ParseHours(CStr(cboHours.Text), hours) Then
        MsgBox "Длительность — число часов, например 6 или 1,5.", vbExclamation, "Ремонт"
        Exit Sub
    End If
    If hours <= 0 Or hours > 72 Then
        MsgBox "Длительность ремонта — от 0,5 до 72 часов.", vbExclamation, "Ремонт"
        Exit Sub
    End If
    mins = CLng(RoundUpTo(hours * 60#, StepMinutes()))
    If mins < StepMinutes() Then mins = StepMinutes()
    If SaveRepair(mEditRow, code, dt, mins, note) Then Unload Me
    Exit Sub
EH:
    MsgBox "Ошибка формы ремонта: " & Err.Description, vbExclamation, "Ремонт"
End Sub

Private Sub btnCancel_Click()
    Unload Me
End Sub

Private Function ParseHours(ByVal s As String, ByRef hours As Double) As Boolean
    Dim dec As String
    dec = mId$(CStr(0.5), 2, 1)
    s = Replace(Trim$(s), ".", dec)
    s = Replace(s, ",", dec)
    If Not IsNumeric(s) Then Exit Function
    hours = CDbl(s)
    ParseHours = True
End Function

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    gRepairEditRow = 0
End Sub
