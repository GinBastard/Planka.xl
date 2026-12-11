Option Explicit

Private WithEvents mOk As MSForms.CommandButton
Private WithEvents mCancel As MSForms.CommandButton
Private mDay As MSForms.ComboBox
Private mMon As MSForms.ComboBox
Private mYear As MSForms.ComboBox
Private mName As MSForms.TextBox

Private Sub UserForm_Initialize()
    Dim i As Long

    Me.Caption = "Новый праздник"
    Me.Width = 336
    Me.Height = 146

    MakeLabel "День", 10, 10
    MakeLabel "Месяц", 58, 10
    MakeLabel "Год", 120, 10
    MakeLabel "Название", 10, 50

    Set mDay = MakeCombo("cboDay", 10, 26, 42)
    Set mMon = MakeCombo("cboMon", 58, 26, 56)
    Set mYear = MakeCombo("cboYear", 120, 26, 66)

    For i = 1 To 31
        mDay.AddItem CStr(i)
    Next i
    For i = 1 To 12
        mMon.AddItem CStr(i)
    Next i
    For i = Year(Date) - 1 To Year(Date) + 3
        mYear.AddItem CStr(i)
    Next i

    Set mName = Me.Controls.Add("Forms.TextBox.1", "tbName", True)
    mName.Left = 10
    mName.Top = 66
    mName.Width = 176
    mName.Height = 16
    mName.Font.Size = 9

    Set mOk = MakeButton("btnOK", "Добавить", 196, 64, 74)
    Set mCancel = MakeButton("btnCancel", "Отмена", 274, 64, 46)

    mDay.Value = CStr(Day(Date))
    mMon.Value = CStr(Month(Date))
    mYear.Value = CStr(Year(Date))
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

Private Sub mOk_Click()
    Dim y As Long, m As Long, d As Long, dt As Date
    On Error GoTo Bad
    y = CLng(mYear.Value)
    m = CLng(mMon.Value)
    d = CLng(mDay.Value)
    If y < 2000 Or y > 2100 Then GoTo Bad
    If m < 1 Or m > 12 Then GoTo Bad
    If d < 1 Or d > Day(DateSerial(y, m + 1, 0)) Then GoTo Bad
    dt = DateSerial(y, m, d)
    If AddHolidayAt(dt, Trim$(mName.Text)) Then Unload Me
    Exit Sub
Bad:
    MsgBox "Проверьте дату: такого дня нет.", vbExclamation, "Праздники"
End Sub

Private Sub mCancel_Click()
    Unload Me
End Sub
