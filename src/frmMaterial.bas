Option Explicit

Private WithEvents mSave As MSForms.CommandButton
Private WithEvents mCancel As MSForms.CommandButton

Private mCode As MSForms.TextBox
Private mName As MSForms.TextBox
Private mUnit As MSForms.ComboBox
Private mQty As MSForms.TextBox
Private mMinQty As MSForms.TextBox
Private mActive As MSForms.CheckBox
Private mNote As MSForms.TextBox

Private Sub UserForm_Initialize()
    Me.Caption = IIf(gMatEditRow > 0, "Изменить сырьё", "Новое сырьё")
    Me.Width = 420
    Me.Height = 226

    MakeLabel "Код", 10, 8, 60
    Set mCode = MakeText("tbCode", 10, 24, 100)

    MakeLabel "Название", 120, 8, 200
    Set mName = MakeText("tbName", 120, 24, 270)

    MakeLabel "Ед. изм.", 10, 48, 60
    Set mUnit = MakeCombo("cboUnit", 10, 64, 100)
    FillUnits

    MakeLabel "Остаток", 120, 48, 70
    Set mQty = MakeText("tbQty", 120, 64, 90)

    MakeLabel "Мин. остаток", 220, 48, 90
    Set mMinQty = MakeText("tbMinQty", 220, 64, 90)

    Set mActive = Me.Controls.Add("Forms.CheckBox.1", "chkActive", True)
    mActive.Left = 330
    mActive.Top = 62
    mActive.Width = 80
    mActive.Height = 16
    mActive.Font.Size = 9
    mActive.Caption = "Активен"
    mActive.Value = True

    MakeLabel "Примечание", 10, 92, 100
    Set mNote = MakeText("tbNote", 10, 108, 390)

    Set mSave = MakeButton("btnSave", IIf(gMatEditRow > 0, "Сохранить", "Добавить"), 10, 150, 110)
    Set mCancel = MakeButton("btnCancel", "Отмена", 128, 150, 90)

    If gMatEditRow > 0 Then
        LoadRow gMatEditRow
        mCode.Locked = True
        mCode.BackColor = RGB(242, 242, 242)
    Else
        mActive.Value = True
        If mUnit.ListCount > 0 Then mUnit.ListIndex = 0
    End If
End Sub

Private Sub FillUnits()
    Dim s As String, parts() As String, i As Long
    s = UnitList()
    If Len(Trim$(s)) = 0 Then
        s = "кг,л,м,м2,шт"
    End If
    parts = Split(s, ",")
    For i = LBound(parts) To UBound(parts)
        If Len(Trim$(parts(i))) > 0 Then mUnit.AddItem Trim$(parts(i))
    Next i
End Sub

Private Sub LoadRow(ByVal r As Long)
    Dim ws As Worksheet
    Dim unitName As String
    Set ws = ShByName(SH_MAT)
    If ws Is Nothing Then Exit Sub
    mCode.Value = CStr(ws.Cells(r, 1).Value)
    mName.Value = CStr(ws.Cells(r, 2).Value)
    unitName = Trim$(CStr(ws.Cells(r, 3).Value))
    SetComboValue mUnit, unitName
    mQty.Value = NumText(AsDbl(ws.Cells(r, 4).Value, 0))
    mMinQty.Value = NumText(AsDbl(ws.Cells(r, 5).Value, 0))
    mActive.Value = (NormCode(CStr(ws.Cells(r, 6).Value)) <> "НЕТ")
    mNote.Value = CStr(ws.Cells(r, 7).Value)
End Sub

' Ставит значение в список единиц. Если такого значения в списке нет,
' оно сначала добавляется: иначе Excel падает с ошибкой 380 «Invalid property value».
Private Sub SetComboValue(ByVal cbo As MSForms.ComboBox, ByVal v As String)
    Dim i As Long
    v = Trim$(v)
    If Len(v) = 0 Then
        On Error Resume Next
        cbo.ListIndex = -1
        On Error GoTo 0
        Exit Sub
    End If
    For i = 0 To cbo.ListCount - 1
        If StrComp(Trim$(cbo.List(i)), v, vbTextCompare) = 0 Then
            cbo.ListIndex = i
            Exit Sub
        End If
    Next i
    cbo.AddItem v
    cbo.ListIndex = cbo.ListCount - 1
End Sub

Private Function NumOk(ByVal s As String) As Boolean
    s = Replace(Trim$(s), ",", ".")
    If Len(s) = 0 Then
        NumOk = True
    Else
        NumOk = IsNumeric(s)
    End If
End Function

Private Sub mSave_Click()
    SaveMaterial
End Sub

Public Sub SaveMaterial()
    Dim ws As Worksheet, r As Long
    Dim code As String, nm As String, unitName As String, note As String
    Dim q As Double, mn As Double

    code = UCase$(Trim$(mCode.Value))
    nm = Trim$(mName.Value)
    unitName = Trim$(mUnit.Value)
    note = Trim$(mNote.Value)

    If Len(code) = 0 Then
        MsgBox "Укажите код сырья.", vbExclamation, "Сырьё"
        Exit Sub
    End If
    If Len(nm) = 0 Then
        MsgBox "Укажите название.", vbExclamation, "Сырьё"
        Exit Sub
    End If
    If Not NumOk(mQty.Value) Then
        MsgBox "Остаток должен быть числом.", vbExclamation, "Сырьё"
        Exit Sub
    End If
    If Not NumOk(mMinQty.Value) Then
        MsgBox "Минимальный остаток должен быть числом.", vbExclamation, "Сырьё"
        Exit Sub
    End If

    q = AsDbl(Replace(Trim$(mQty.Value), ",", "."), 0)
    mn = AsDbl(Replace(Trim$(mMinQty.Value), ",", "."), 0)

    If q < 0 Or mn < 0 Then
        MsgBox "Количество не может быть отрицательным.", vbExclamation, "Сырьё"
        Exit Sub
    End If

    Set ws = ShByName(SH_MAT)
    If ws Is Nothing Then Exit Sub

    If gMatEditRow > 0 Then
        r = gMatEditRow
    Else
        r = LastRowOf(ws, 1) + 1
        If r < 4 Then r = 4
    End If

    If HasDupMaterial(ws, r, code) Then
        MsgBox "Сырьё с кодом «" & code & "» уже есть в списке.", vbExclamation, "Сырьё"
        Exit Sub
    End If

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    ws.Cells(r, 1).Value = code
    ws.Cells(r, 2).Value = nm
    ws.Cells(r, 3).Value = unitName
    ws.Cells(r, 4).Value = q
    ws.Cells(r, 5).Value = mn
    ws.Cells(r, 6).Value = IIf(mActive.Value = True, "Да", "Нет")
    ws.Cells(r, 7).Value = note
    ws.Range(ws.Cells(r, 1), ws.Cells(r, 7)).BorderAround xlContinuous, xlThin, , RGB(210, 210, 210)
    Application.EnableEvents = True
    Application.ScreenUpdating = True

    PaintMaterials
    ws.Activate
    ws.Cells(r, 1).Select
    Unload Me
End Sub

Private Function HasDupMaterial(ByVal ws As Worksheet, ByVal myRow As Long, ByVal code As String) As Boolean
    Dim r As Long, last As Long
    last = LastRowOf(ws, 1)
    For r = 4 To last
        If r <> myRow Then
            If NormCode(CStr(ws.Cells(r, 1).Value)) = NormCode(code) Then
                HasDupMaterial = True
                Exit Function
            End If
        End If
    Next r
End Function

Private Sub mCancel_Click()
    Unload Me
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
    ' 0 — можно выбрать из списка или вписать своё (единицы из базы могут быть любыми)
    c.Style = 0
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
