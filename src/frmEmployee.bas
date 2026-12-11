Option Explicit

Private WithEvents mSave As MSForms.CommandButton
Private WithEvents mCancel As MSForms.CommandButton
Private WithEvents mShop As MSForms.ComboBox

Private mId As MSForms.TextBox
Private mFio As MSForms.TextBox
Private mRank As MSForms.TextBox
Private WithEvents mTeam As MSForms.ComboBox
Private mActive As MSForms.CheckBox
Private mNote As MSForms.TextBox

Private Sub UserForm_Initialize()
    Me.Caption = IIf(gEmpEditRow > 0, "Изменить сотрудника", "Новый сотрудник")
    Me.Width = 420
    Me.Height = 226

    MakeLabel "ID", 10, 8, 40
    Set mId = MakeText("tbId", 10, 24, 60)

    MakeLabel "ФИО", 78, 8, 200
    Set mFio = MakeText("tbFio", 78, 24, 310)

    MakeLabel "Разряд", 10, 48, 60
    Set mRank = MakeText("tbRank", 10, 64, 60)

    MakeLabel "№ смены (бригада)", 78, 48, 130
    Set mTeam = MakeCombo("cboTeam", 78, 64, 140)
    FillTeams

    MakeLabel "Цех", 226, 48, 60
    Set mShop = MakeCombo("cboShop", 226, 64, 110)
    mShop.AddItem "Основной"
    mShop.AddItem "Праймер"

    Set mActive = Me.Controls.Add("Forms.CheckBox.1", "chkActive", True)
    mActive.Left = 10
    mActive.Top = 94
    mActive.Width = 100
    mActive.Height = 16
    mActive.Font.Size = 9
    mActive.Caption = "Активен"
    mActive.Value = True

    MakeLabel "Примечание", 10, 116, 100
    Set mNote = MakeText("tbNote", 10, 132, 390)

    Set mSave = MakeButton("btnSave", IIf(gEmpEditRow > 0, "Сохранить", "Добавить"), 10, 160, 110)
    Set mCancel = MakeButton("btnCancel", "Отмена", 128, 160, 90)

    If gEmpEditRow > 0 Then
        LoadRow gEmpEditRow
        mId.Locked = True
        mId.BackColor = RGB(242, 242, 242)
    Else
        mId.Text = CStr(NextEmployeeId())
        mActive.Value = True
        If mTeam.ListCount > 0 Then mTeam.ListIndex = 0
        mShop.ListIndex = 0
    End If
    If NormCode(mTeam.Text) = "ПРАЙМЕР" Then
        mShop.Text = "Праймер"
    ElseIf Len(Trim$(mTeam.Text)) > 0 Then
        mShop.Text = "Основной"
    End If
End Sub

Private Function NextEmployeeId() As Long
    Dim ws As Worksheet, r As Long, last As Long, mx As Long, n As Long
    Set ws = ShByName(SH_EMP)
    If ws Is Nothing Then
        NextEmployeeId = 1
        Exit Function
    End If
    last = LastRowOf(ws, 1)
    For r = 4 To last
        If IsNumeric(ws.Cells(r, 1).Value) Then
            n = CLng(ws.Cells(r, 1).Value)
            If n > mx Then mx = n
        End If
    Next r
    NextEmployeeId = mx + 1
End Function

Private Sub FillTeams()
    Dim ws As Worksheet, r As Long
    Set ws = ShByName(SH_SET)
    If ws Is Nothing Then Exit Sub
    For r = 3 To 20
        If Len(Trim$(CStr(ws.Cells(r, 6).Value))) > 0 Then
            mTeam.AddItem Trim$(CStr(ws.Cells(r, 6).Value))
        End If
    Next r
End Sub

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

Private Sub LoadRow(ByVal r As Long)
    Dim ws As Worksheet
    Set ws = ShByName(SH_EMP)
    If ws Is Nothing Then Exit Sub
    mId.Text = CStr(ws.Cells(r, 1).Value)
    mFio.Text = CStr(ws.Cells(r, 2).Value)
    mRank.Text = CStr(ws.Cells(r, 3).Value)
    mTeam.Text = CStr(ws.Cells(r, 4).Value)
    mShop.Text = CStr(ws.Cells(r, 5).Value)
    If Len(Trim$(mShop.Text)) = 0 Then mShop.Text = ShopForTeam(mTeam.Text)
    mActive.Value = (NormCode(CStr(ws.Cells(r, 6).Value)) <> "НЕТ")
    mNote.Text = CStr(ws.Cells(r, 7).Value)
End Sub

Private Sub mShop_Change()
    ' при пустом цехе подсказываем по бригаде
    If Len(Trim$(mShop.Text)) = 0 Then mShop.Text = ShopForTeam(mTeam.Text)
End Sub

Private Sub mTeam_Change()
    If NormCode(mTeam.Text) = "ПРАЙМЕР" Then
        mShop.Text = "Праймер"
    ElseIf Len(Trim$(mTeam.Text)) > 0 Then
        mShop.Text = "Основной"
    End If
End Sub

Private Sub mSave_Click()
    SaveEmployee
End Sub

Public Sub SaveEmployee()
    Dim ws As Worksheet, r As Long, id As String
    Dim fio As String, team As String, shop As String

    id = Trim$(mId.Text)
    fio = Trim$(mFio.Text)
    team = Trim$(mTeam.Text)
    shop = Trim$(mShop.Text)
    If mTeam.ListIndex < 0 Or Len(team) = 0 Then
        MsgBox "Выберите номер смены.", vbExclamation, "Сотрудник"
        Exit Sub
    End If
    If Len(shop) = 0 Then shop = ShopForTeam(team)
    If (NormCode(team) = "ПРАЙМЕР" And ShopName(shop) <> "Праймер") Or _
       (NormCode(team) <> "ПРАЙМЕР" And ShopName(shop) <> "Основной") Then
        MsgBox "Цех не совпадает с номером смены: смена «Праймер» работает только в цехе «Праймер», остальные смены — в «Основной»." & vbCrLf & _
               "Сохранение отменено.", vbExclamation, "Сотрудник"
        Exit Sub
    End If

    If Len(id) = 0 Then
        MsgBox "Укажите ID сотрудника.", vbExclamation, "Сотрудник"
        Exit Sub
    End If
    If Len(fio) = 0 Then
        MsgBox "Укажите ФИО.", vbExclamation, "Сотрудник"
        Exit Sub
    End If

    Set ws = ShByName(SH_EMP)
    If ws Is Nothing Then Exit Sub

    If gEmpEditRow > 0 Then
        r = gEmpEditRow
    Else
        r = LastRowOf(ws, 1) + 1
        If r < 4 Then r = 4
    End If

    ' проверка повтора ID
    If HasDupId(ws, r, id) Then
        MsgBox "Сотрудник с ID «" & id & "» уже есть в списке.", vbExclamation, "Сотрудник"
        Exit Sub
    End If

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    ws.Cells(r, 1).Value = id
    ws.Cells(r, 2).Value = fio
    ws.Cells(r, 3).Value = Trim$(mRank.Text)
    ws.Cells(r, 4).Value = team
    ws.Cells(r, 5).Value = shop
    ws.Cells(r, 6).Value = IIf(mActive.Value = True, "Да", "Нет")
    ws.Cells(r, 7).Value = Trim$(mNote.Text)
    ws.Range(ws.Cells(r, 1), ws.Cells(r, 7)).BorderAround xlContinuous, xlThin, , RGB(210, 210, 210)
    Application.EnableEvents = True
    Application.ScreenUpdating = True

    SyncRoster
    RepaintRoster
    ws.Activate
    ws.Cells(r, 1).Select
    Unload Me
End Sub

Private Function HasDupId(ByVal ws As Worksheet, ByVal myRow As Long, ByVal id As String) As Boolean
    Dim r As Long, last As Long
    last = LastRowOf(ws, 1)
    For r = 4 To last
        If r <> myRow Then
            If NormCode(CStr(ws.Cells(r, 1).Value)) = NormCode(id) Then
                HasDupId = True
                Exit Function
            End If
        End If
    Next r
End Function

Private Sub mCancel_Click()
    Unload Me
End Sub

