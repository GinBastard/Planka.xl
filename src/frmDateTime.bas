Option Explicit

Public TargetCell As Range

Private WithEvents mOk As MSForms.CommandButton
Private WithEvents mCancel As MSForms.CommandButton
Private mDay As MSForms.ComboBox
Private mMon As MSForms.ComboBox
Private mYear As MSForms.ComboBox
Private mHour As MSForms.ComboBox
Private mMin As MSForms.ComboBox

Private Sub UserForm_Initialize()
    Dim i As Long

    Me.Caption = "Дата и время начала"
    Me.Width = 340
    Me.Height = 138

    MakeLabel "День", 10, 10
    MakeLabel "Месяц", 58, 10
    MakeLabel "Год", 120, 10
    MakeLabel "Час", 196, 10
    MakeLabel "Минуты", 250, 10

    Set mDay = MakeCombo("cboDay", 10, 26, 42)
    Set mMon = MakeCombo("cboMon", 58, 26, 56)
    Set mYear = MakeCombo("cboYear", 120, 26, 66)
    Set mHour = MakeCombo("cboHour", 196, 26, 44)
    Set mMin = MakeCombo("cboMin", 250, 26, 62)

    For i = 1 To 31
        mDay.AddItem CStr(i)
    Next i
    For i = 1 To 12
        mMon.AddItem CStr(i)
    Next i
    For i = Year(Date) - 1 To Year(Date) + 3
        mYear.AddItem CStr(i)
    Next i
    For i = 0 To 23
        mHour.AddItem Format$(i, "00")
    Next i
    For i = 0 To 3
        mMin.AddItem Format$(i * 15, "00")
    Next i

    Set mOk = MakeButton("btnOK", "Вставить", 196, 62, 70)
    Set mCancel = MakeButton("btnCancel", "Отмена", 272, 62, 54)

    FillFromCell
End Sub

Private Sub MakeLabel(ByVal cap As String, ByVal l As Double, ByVal t As Double)
    Dim c As Object
    Set c = Me.Controls.Add("Forms.Label.1", "lbl" & CStr(Int(l)) & "_" & CStr(Int(t)), True)
    c.Caption = cap
    c.Left = l
    c.Top = t
    c.Width = 60
    c.Height = 12
    c.Font.Size = 8
End Sub

Private Function MakeCombo(ByVal nm As String, ByVal l As Double, ByVal t As Double, ByVal w As Double) As MSForms.ComboBox
    Dim c As MSForms.ComboBox
    Set c = Me.Controls.Add("Forms.ComboBox.1", nm, True)
    c.Left = l
    c.Top = t
    c.Width = w
    c.Height = 16
    c.Style = 2
    c.Font.Size = 9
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

Private Sub FillFromCell()
    Dim v As Date
    If TargetCell Is Nothing Then
        v = Now
    ElseIf IsDate(TargetCell.Value) Then
        v = CDate(TargetCell.Value)
    ElseIf IsNumeric(TargetCell.Value) Then
        If CDbl(TargetCell.Value) > 1000 Then
            v = CDate(CDbl(TargetCell.Value))
        Else
            v = Now
        End If
    Else
        v = Now
    End If
    mDay.Value = CStr(Day(v))
    mMon.Value = CStr(Month(v))
    mYear.Value = CStr(Year(v))
    mHour.Value = Format$(Hour(v), "00")
    mMin.Value = Format$((Minute(v) \ 15) * 15, "00")
End Sub

Private Sub mOk_Click()
    Dim y As Long, m As Long, d As Long, hh As Long, mi As Long
    On Error GoTo Bad
    y = CLng(mYear.Value)
    m = CLng(mMon.Value)
    d = CLng(mDay.Value)
    hh = CLng(mHour.Value)
    mi = CLng(mMin.Value)
    If d < 1 Or d > Day(DateSerial(y, m + 1, 0)) Then GoTo Bad
    If TargetCell Is Nothing Then
        Unload Me
        Exit Sub
    End If
    Application.EnableEvents = False
    TargetCell.Value = DateSerial(y, m, d) + TimeSerial(hh, mi, 0)
    TargetCell.NumberFormat = "dd.mm.yyyy hh:mm"
    Application.EnableEvents = True
    Unload Me
    Exit Sub
Bad:
    Application.EnableEvents = True
    MsgBox "Такой даты нет. Проверьте день и месяц.", vbExclamation, "Дата и время"
End Sub

Private Sub mCancel_Click()
    Unload Me
End Sub
