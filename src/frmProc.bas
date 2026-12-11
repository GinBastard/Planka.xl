Option Explicit

Private WithEvents mSave As MSForms.CommandButton
Private WithEvents mCancel As MSForms.CommandButton
Private WithEvents mColor As MSForms.ComboBox
Private WithEvents mFilterWidthMin As MSForms.TextBox
Private WithEvents mFilterWidthMax As MSForms.TextBox
Private WithEvents mFilterThickMin As MSForms.TextBox
Private WithEvents mFilterThickMax As MSForms.TextBox
Private WithEvents mFilterView As MSForms.ComboBox
Private WithEvents mFilterMark As MSForms.ComboBox
Private WithEvents mFilterReset As MSForms.CommandButton
Private WithEvents mAddProd As MSForms.CommandButton
Private WithEvents mAfterChk As MSForms.CheckBox
Private WithEvents mAfterCombo As MSForms.ComboBox
Private WithEvents mSetupBefore As MSForms.CheckBox
Private WithEvents mSetupAfter As MSForms.CheckBox
Private WithEvents mSetupMin As MSForms.TextBox
Private WithEvents mSetupPeople As MSForms.TextBox

Private mOrder As MSForms.TextBox
Private mClient As MSForms.TextBox
Private WithEvents mLine As MSForms.ComboBox
Private WithEvents mProd As MSForms.ComboBox
Private WithEvents mQty As MSForms.TextBox
Private mUnit As MSForms.TextBox
Private WithEvents mPeople As MSForms.TextBox
Private WithEvents mSpeed As MSForms.TextBox
Private WithEvents mStreams As MSForms.TextBox
Private mNote As MSForms.TextBox
Private mPrev As MSForms.Label
Private mAuto As MSForms.CheckBox
Private mDay As MSForms.ComboBox
Private mMon As MSForms.ComboBox
Private mYear As MSForms.ComboBox
Private mHour As MSForms.ComboBox
Private mMin As MSForms.ComboBox
Private mFilterCount As MSForms.Label

Private mLineCodes() As String
Private mProdCodes() As String
Private mLastProd As String
Private mFilling As Boolean
Private mNormalizing As Boolean
Private mSetupManual As Boolean
Private mCommentOnly As Boolean
Private mSettingSetupDefault As Boolean
Private mAfterRows() As Long
Private mPaletteItems As Collection

Private Sub UserForm_Initialize()
    mCommentOnly = gProcCommentOnly
    Dim i As Long, markParts() As String, mi As Long
    Dim linePreset As String, startPreset As Date, autoPreset As Boolean
    Dim presetProd As ProdRec, compatibleProduct As Boolean

    linePreset = Trim$(gProcPresetLine)
    startPreset = gProcPresetStart
    autoPreset = gProcPresetAuto
    
    Me.Caption = IIf(gProcEditRow > 0, "Изменить процесс", "Новый процесс")
    Me.Width = 607
    Me.Height = 472
    mFilling = True
    
    MakeLabel "Заказ", 10, 8, 90
    Set mOrder = MakeText("tbOrder", 10, 24, 100)
    MakeLabel "Клиент", 118, 8, 120
    Set mClient = MakeText("tbClient", 118, 24, 300)
    Set mAddProd = MakeButton("btnAddProduct", "Добавить новый продукт", 430, 22, 160)
    mAddProd.Height = 20
    
    ' ---- предварительный фильтр: диапазоны ширины/толщины, вид и марка
    MakeLabel "Ширина от / до", 10, 48, 105
    Set mFilterWidthMin = MakeText("tbFilterWidthMin", 10, 64, 48)
    Set mFilterWidthMax = MakeText("tbFilterWidthMax", 64, 64, 48)
    MakeLabel "Толщина от / до", 122, 48, 105
    Set mFilterThickMin = MakeText("tbFilterThickMin", 122, 64, 48)
    Set mFilterThickMax = MakeText("tbFilterThickMax", 176, 64, 48)
    
    MakeLabel "Вид", 234, 48, 50
    Set mFilterView = MakeCombo("cboFilterView", 234, 64, 72)
    mFilterView.AddItem "Любой"
    mFilterView.AddItem "ПФ"
    mFilterView.AddItem "ПЭ"
    mFilterView.AddItem "ГП"
    mFilterView.ListIndex = 0
    
    MakeLabel "Марка", 314, 48, 55
    Set mFilterMark = MakeCombo("cboFilterMark", 314, 64, 120)
    mFilterMark.AddItem "Любая"
    markParts = Split(MarkList(), ",")
    For mi = LBound(markParts) To UBound(markParts)
        If Len(Trim$(markParts(mi))) > 0 Then mFilterMark.AddItem Trim$(markParts(mi))
    Next mi
    mFilterMark.ListIndex = 0
    
    Set mFilterReset = MakeButton("btnFilterReset", "Сброс", 442, 62, 70)
    mFilterReset.Height = 20
    Set mFilterCount = Me.Controls.Add("Forms.Label.1", "lblFilterCount", True)
    mFilterCount.Left = 520
    mFilterCount.Top = 66
    mFilterCount.Width = 100
    mFilterCount.Height = 14
    mFilterCount.Font.Size = 8
    
    MakeLabel "Продукт", 10, 98, 80
    Set mProd = MakeCombo("cboProd", 10, 114, 280)
    MakeLabel "Линия (только подходящего типа)", 300, 98, 280
    Set mLine = MakeCombo("cboLine", 300, 114, 280)
    
    MakeLabel "Кол-во", 10, 138, 60
    Set mQty = MakeText("tbQty", 10, 154, 78)
    MakeLabel "Ед.", 96, 138, 34
    Set mUnit = MakeText("tbUnit", 96, 154, 40)
    mUnit.Text = "м"
    MakeLabel "Люди", 144, 138, 40
    Set mPeople = MakeText("tbPeople", 144, 154, 36)
    MakeLabel "Скорость", 188, 138, 60
    Set mSpeed = MakeText("tbSpeed", 188, 154, 48)
    MakeLabel "Ручьи", 244, 138, 40
    Set mStreams = MakeText("tbStreams", 244, 154, 36)
    
    MakeLabel "Начало (день / месяц / год, час : мин)", 10, 178, 300
    Set mDay = MakeCombo("cboDay", 10, 194, 42)
    Set mMon = MakeCombo("cboMon", 58, 194, 56)
    Set mYear = MakeCombo("cboYear", 120, 194, 66)
    Set mHour = MakeCombo("cboHour", 196, 194, 44)
    Set mMin = MakeCombo("cboMin", 246, 194, 50)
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

    Set mAfterChk = Me.Controls.Add("Forms.CheckBox.1", "chkAfter", True)
    mAfterChk.Left = 320
    mAfterChk.Top = 176
    mAfterChk.Width = 170
    mAfterChk.Height = 16
    mAfterChk.Font.Size = 9
    mAfterChk.Caption = "Начать после процесса"
    mAfterChk.Value = False
    Set mAfterCombo = MakeCombo("cboAfter", 320, 194, 270)
    mAfterCombo.Enabled = False

    MakeLabel "Цвет", 10, 226, 40
    Set mColor = MakeCombo("cboColor", 10, 242, 54)
    For i = 1 To PaletteSize()
        mColor.AddItem CStr(i)
    Next i
    mColor.Visible = False
    Set mPrev = Me.Controls.Add("Forms.Label.1", "lblPrev", True)
    mPrev.Left = 138: mPrev.Top = 242: mPrev.Width = 18: mPrev.Height = 26
    mPrev.BorderStyle = 1
    MakeLabel "Примечание", 164, 226, 80
    Set mNote = MakeText("tbNote", 164, 242, 326)
    BuildColorPalette
    
    MakeLabel "Переналадка", 10, 290, 90
    Set mSetupBefore = Me.Controls.Add("Forms.CheckBox.1", "chkSetupBefore", True)
    mSetupBefore.Left = 10: mSetupBefore.Top = 306: mSetupBefore.Width = 90: mSetupBefore.Height = 16
    mSetupBefore.Caption = "До"
    Set mSetupAfter = Me.Controls.Add("Forms.CheckBox.1", "chkSetupAfter", True)
    mSetupAfter.Left = 105: mSetupAfter.Top = 306: mSetupAfter.Width = 90: mSetupAfter.Height = 16
    mSetupAfter.Caption = "После"
    MakeLabel "Минуты", 205, 290, 55
    Set mSetupMin = MakeText("tbSetupMin", 205, 306, 58)
    MakeLabel "Люди", 274, 290, 45
    Set mSetupPeople = MakeText("tbSetupPeople", 274, 306, 50)
    mSetupMin.Text = "30"
    mSetupPeople.Text = ""
    mSetupManual = False

    Set mAuto = Me.Controls.Add("Forms.CheckBox.1", "chkAuto", True)
    mAuto.Left = 10: mAuto.Top = 330: mAuto.Width = 360: mAuto.Height = 16
    mAuto.Font.Size = 9
    mAuto.Caption = "Пересчитать Гант сразу после сохранения"
    mAuto.Value = (gProcEditRow > 0 Or autoPreset)
    MakeLabel "Пустые «Люди», «Скорость», «Ручьи» берутся из продукта, затем из линии.", 10, 352, 500
    Set mSave = MakeButton("btnSave", IIf(gProcEditRow > 0, "Сохранить", "Добавить"), 10, 378, 110)
    Set mCancel = MakeButton("btnCancel", "Отмена", 128, 378, 90)
    
    mFilling = True
    FillProdCombo
    FillLineCombo
    FillAfterCombo
    mFilling = False
    If gProcEditRow > 0 Then
        LoadRow gProcEditRow
        If mCommentOnly Then LockCommentOnly
        FillAfterCombo
    Else
        SetDefaultDate
        mOrder.Text = NextOrderNo()
        If mColor.ListCount > 0 Then mColor.ListIndex = Application.Min(CInt(RandomColorIndex()) - 1, mColor.ListCount - 1)
        If mProd.ListIndex >= 0 Then mLastProd = mProdCodes(mProd.ListIndex + 1)
        mProd_Change
        If linePreset <> "" Then
            ' Select the first product compatible with the Gantt line.
            compatibleProduct = False
            For i = LBound(mProdCodes) To UBound(mProdCodes)
                presetProd = GetProduct(mProdCodes(i))
                If LineAllowsType(GetLine(linePreset).kind, presetProd.kind) Then
                    mProd.ListIndex = i - 1
                    mLastProd = mProdCodes(i)
                    compatibleProduct = True
                    Exit For
                End If
            Next i
            If compatibleProduct Then mProd_Change
            FillLineCombo linePreset
        End If
        If startPreset > 0 Then SetDateCombos startPreset
        UpdateSetupDefaults
        ' Product and setup events can rebuild the line list; force the clicked line last.
        If linePreset <> "" Then
            For i = LBound(mLineCodes) To UBound(mLineCodes)
                If NormCode(mLineCodes(i)) = NormCode(linePreset) Then
                    mLine.ListIndex = i - 1
                    Exit For
                End If
            Next i
            UpdateSetupDefaults
        End If
    End If
    gProcPresetLine = ""
    gProcPresetStart = 0
    gProcPresetAuto = False
End Sub

' ---------- вспомогательные контролы ----------

' Завершённый процесс: разрешено менять только примечание
' Завершённый процесс: разрешено менять только примечание.
' Подпись «Примечание» и само поле примечания остаются обычными на вид,
' остальные элементы блокируются и выглядят неактивными.
Private Sub LockCommentOnly()
    Dim c As Object, keep As Boolean
    For Each c In Me.Controls
        keep = False
        Select Case LCase$(c.Name)
        Case "tbnote", "btnsave", "btncancel"
            keep = True
        Case Else
            If TypeName(c) = "Label" Then
                If InStr(1, CStr(c.Caption), "Примечание", vbTextCompare) > 0 Then keep = True
            End If
        End Select
        If Not keep Then
            On Error Resume Next
            c.Enabled = False
            On Error GoTo 0
        End If
    Next c
    On Error Resume Next
    mAuto.Value = False
    On Error GoTo 0
    Me.Caption = "Завершённый процесс: только примечание"
    mSave.Caption = "Сохранить примечание"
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

' ---------- справочники ----------

Private Sub FillLineCombo(Optional ByVal keepCode As String = "")
    Dim ws As Worksheet, r As Long, last As Long, n As Long, code As String, nm As String
    Dim prodKind As String, prodShop As String, ok As Boolean
    Dim keep As Long
    ReDim mLineCodes(1 To 1)
    n = 0
    Set ws = ShByName(SH_LINES)
    If ws Is Nothing Then Exit Sub
    If mProd.ListIndex >= 0 Then
        prodKind = GetProduct(mProdCodes(mProd.ListIndex + 1)).kind
    End If
    keep = -1
    mLine.Clear
    last = LastRowOf(ws, 1)
    For r = 4 To last
        code = Trim$(CStr(ws.Cells(r, 1).Value))
        If Len(code) > 0 Then
            If NormCode(CStr(ws.Cells(r, 8).Value)) <> "НЕТ" Then
                If LineAllowsType(CStr(ws.Cells(r, 3).Value), prodKind) Then
                    n = n + 1
                    ReDim Preserve mLineCodes(1 To n)
                    mLineCodes(n) = code
                    nm = Trim$(CStr(ws.Cells(r, 2).Value))
                    mLine.AddItem code & IIf(Len(nm) > 0, " — " & nm, "")
                    If NormCode(code) = NormCode(keepCode) Then keep = n - 1
                End If
            End If
        End If
    Next r
    If keep >= 0 Then
        mLine.ListIndex = keep
    ElseIf Len(keepCode) = 0 Then
        If mLine.ListCount > 0 Then mLine.ListIndex = 0
    End If
End Sub

Private Sub FillProdCombo()
    Dim ws As Worksheet, r As Long, last As Long, n As Long, code As String, nm As String, Mark As String
    Dim keepCode As String, invalid As Boolean
    ReDim mProdCodes(1 To 1)
    n = 0
    Set ws = ShByName(SH_PROD)
    If ws Is Nothing Then Exit Sub
    last = LastRowOf(ws, 1)
    For r = 4 To last
        code = Trim$(CStr(ws.Cells(r, 1).Value))
        If Len(code) > 0 Then
            If NormCode(CStr(ws.Cells(r, 20).Value)) <> "НЕТ" Then
                If ProductMatchesFilter(ws, r, invalid) Then
                    n = n + 1
                    ReDim Preserve mProdCodes(1 To n)
                    mProdCodes(n) = code
                    nm = Trim$(CStr(ws.Cells(r, 3).Value))
                    If Len(nm) = 0 Then nm = Trim$(CStr(ws.Cells(r, 2).Value))
                    Mark = Trim$(CStr(ws.Cells(r, 4).Value))
                    If Len(Mark) > 0 Then nm = Mark & " / " & nm
                    mProd.AddItem code & IIf(Len(nm) > 0, " — " & nm, "")
                End If
            End If
        End If
    Next r
    If Not mFilterCount Is Nothing Then
        If invalid Then
            mFilterCount.Caption = "Проверьте фильтр"
        Else
            mFilterCount.Caption = "Найдено: " & CStr(n)
        End If
    End If
    If n > 0 Then mProd.ListIndex = 0
End Sub

Private Function ProductMatchesFilter(ByVal ws As Worksheet, ByVal r As Long, ByRef invalid As Boolean) As Boolean
    Dim v As Double, x As Double, ok As Boolean, s As String
    ProductMatchesFilter = False

    s = Trim$(mFilterWidthMin.Text)
    If Len(s) > 0 Then
        x = FilterNumber(s, ok)
        If Not ok Then invalid = True: Exit Function
        v = AsDbl(ws.Cells(r, 8).Value)
        If v < x Then Exit Function
    End If
    s = Trim$(mFilterWidthMax.Text)
    If Len(s) > 0 Then
        x = FilterNumber(s, ok)
        If Not ok Then invalid = True: Exit Function
        v = AsDbl(ws.Cells(r, 8).Value)
        If v > x Then Exit Function
    End If
    s = Trim$(mFilterThickMin.Text)
    If Len(s) > 0 Then
        x = FilterNumber(s, ok)
        If Not ok Then invalid = True: Exit Function
        v = AsDbl(ws.Cells(r, 9).Value)
        If v < x Then Exit Function
    End If
    s = Trim$(mFilterThickMax.Text)
    If Len(s) > 0 Then
        x = FilterNumber(s, ok)
        If Not ok Then invalid = True: Exit Function
        v = AsDbl(ws.Cells(r, 9).Value)
        If v > x Then Exit Function
    End If
    If Not mFilterView Is Nothing Then
        If mFilterView.ListIndex > 0 Then
            If NormCode(CStr(ws.Cells(r, 6).Value)) <> NormCode(mFilterView.Value) Then Exit Function
        End If
    End If
    If Not mFilterMark Is Nothing Then
        If mFilterMark.ListIndex > 0 Then
            If NormCode(CStr(ws.Cells(r, 4).Value)) <> NormCode(mFilterMark.Value) Then Exit Function
        End If
    End If
    If Len(Trim$(gProcPresetLine)) > 0 Then
        If Not LineAllowsType(GetLine(gProcPresetLine).kind, CStr(ws.Cells(r, 5).Value)) Then Exit Function
    End If
    ProductMatchesFilter = True
End Function

Private Function FilterNumber(ByVal s As String, ByRef ok As Boolean) As Double
    Dim t As String, i As Long, ch As String, dots As Long, digits As Long
    t = Replace(Replace(Trim$(s), " ", ""), Chr$(160), "")
    t = Replace(t, ",", ".")
    ok = False
    If Len(t) = 0 Then Exit Function
    If Left$(t, 1) = "-" Then t = mId$(t, 2)
    For i = 1 To Len(t)
        ch = mId$(t, i, 1)
        If ch = "." Then
            dots = dots + 1
            If dots > 1 Then Exit Function
        ElseIf ch >= "0" And ch <= "9" Then
            digits = digits + 1
        Else
            Exit Function
        End If
    Next i
    If digits = 0 Then Exit Function
    FilterNumber = Val(t)
    ok = True
End Function

Private Sub UpdateProductFilter()
    Dim keep As String
    If mFilling Then Exit Sub
    If mProd.ListIndex >= 0 Then keep = mProdCodes(mProd.ListIndex + 1)
    mFilling = True
    mProd.Clear
    FillProdCombo
    If Len(keep) > 0 Then
        Dim i As Long
        For i = LBound(mProdCodes) To UBound(mProdCodes)
            If NormCode(mProdCodes(i)) = NormCode(keep) Then
                mProd.ListIndex = i - 1
                Exit For
            End If
        Next i
    End If
    mFilling = False
    If mProd.ListIndex >= 0 Then
        mLastProd = mProdCodes(mProd.ListIndex + 1)
        mProd_Change
    Else
        mLastProd = ""
        mLine.Clear
        mSpeed.Text = ""
        mPeople.Text = ""
        mStreams.Text = ""
    End If
End Sub

Private Sub mFilterWidthMin_Change()
    NormalizeNumBox mFilterWidthMin
    UpdateProductFilter
End Sub

Private Sub mFilterWidthMax_Change()
    NormalizeNumBox mFilterWidthMax
    UpdateProductFilter
End Sub

Private Sub mFilterThickMin_Change()
    NormalizeNumBox mFilterThickMin
    UpdateProductFilter
End Sub

Private Sub mFilterThickMax_Change()
    NormalizeNumBox mFilterThickMax
    UpdateProductFilter
End Sub

Private Sub mFilterView_Change()
    UpdateProductFilter
End Sub

Private Sub mFilterMark_Change()
    UpdateProductFilter
End Sub

' Кнопка «Добавить новый продукт»: закрываем форму процесса, открываем «Продукты»
' и форму нового продукта с Видом и Маркой из фильтра (если они выбраны)
Private Sub mAddProd_Click()
    Dim pv As String, mk As String, ok As Boolean, ok2 As Boolean
    Dim n1 As Double, n2 As Double
    Dim kindValue As String, wMin As String, wMax As String, tMin As String, tMax As String
    pv = ""
    mk = ""
    kindValue = ""
    If mFilterView.ListIndex > 0 Then pv = Trim$(mFilterView.Value)
    If mFilterMark.ListIndex > 0 Then mk = Trim$(mFilterMark.Value)
    If mLine.ListIndex >= 0 Then kindValue = GetLine(mLineCodes(mLine.ListIndex + 1)).kind
    wMin = Trim$(mFilterWidthMin.Text): wMax = Trim$(mFilterWidthMax.Text)
    tMin = Trim$(mFilterThickMin.Text): tMax = Trim$(mFilterThickMax.Text)
    gProdPresetView = pv
    gProdPresetMark = mk
    gProdPresetKind = kindValue
    gProdPresetWidth = "": gProdPresetThick = ""
    If Len(wMin) > 0 And Len(wMax) > 0 Then
        n1 = FilterNumber(wMin, ok): n2 = FilterNumber(wMax, ok2)
        If ok And ok2 Then If Abs(n1 - n2) < 0.000001 Then gProdPresetWidth = wMin
    End If
    If Len(tMin) > 0 And Len(tMax) > 0 Then
        n1 = FilterNumber(tMin, ok): n2 = FilterNumber(tMax, ok2)
        If ok And ok2 Then If Abs(n1 - n2) < 0.000001 Then gProdPresetThick = tMin
    End If
    gProdEditRow = 0
    gProdBaseRow = 0
    Unload Me
    Dim ws As Worksheet
    Set ws = ShByName(SH_PROD)
    If Not ws Is Nothing Then ws.Activate
    frmProduct.Show
End Sub

Private Sub mLine_Change()
    If mFilling Then Exit Sub
    If Not mAfterCombo Is Nothing Then FillAfterCombo
    If Not mSetupManual Then UpdateSetupDefaults
End Sub

Private Sub mSetupMin_Change()
    NormalizeNumBox mSetupMin
    If Not mSettingSetupDefault Then mSetupManual = True
End Sub

Private Sub mSetupPeople_Change()
    NormalizeNumBox mSetupPeople
    If Not mSettingSetupDefault Then mSetupManual = True
End Sub

Private Sub mSetupBefore_Click()
    If mSetupBefore.Value Then EnsureSetupPeopleDefault
End Sub

Private Sub mSetupAfter_Click()
    If mSetupAfter.Value Then EnsureSetupPeopleDefault
End Sub

Private Sub EnsureSetupPeopleDefault()
    Dim pr As ProdRec, lr As LineRec, peopleValue As Double, parseOk As Boolean
    If Len(Trim$(mSetupPeople.Text)) > 0 Then Exit Sub
    If mProd.ListIndex >= 0 Then pr = GetProduct(mProdCodes(mProd.ListIndex + 1))
    If mLine.ListIndex >= 0 Then lr = GetLine(mLineCodes(mLine.ListIndex + 1))
    peopleValue = pr.People
    If peopleValue <= 0 Then peopleValue = lr.People
    If peopleValue <= 0 Then peopleValue = ParseNum(mPeople.Text, parseOk)
    If peopleValue <= 0 Then peopleValue = 1
    mSettingSetupDefault = True
    mSetupPeople.Text = NumToText(peopleValue)
    mSettingSetupDefault = False
End Sub

Private Sub UpdateSetupDefaults()
    Dim pr As ProdRec, lr As LineRec, peopleValue As Double, parseOk As Boolean
    If mSetupManual Then Exit Sub
    If mProd.ListIndex >= 0 Then pr = GetProduct(mProdCodes(mProd.ListIndex + 1))
    If mLine.ListIndex >= 0 Then lr = GetLine(mLineCodes(mLine.ListIndex + 1))
    mSettingSetupDefault = True
    If pr.setupMin > 0 Then
        mSetupMin.Text = CStr(pr.setupMin)
    ElseIf gProcEditRow = 0 Or Len(Trim$(mSetupMin.Text)) = 0 Then
        mSetupMin.Text = "30"
    End If
    peopleValue = pr.People
    If peopleValue <= 0 Then peopleValue = lr.People
    If peopleValue <= 0 Then peopleValue = ParseNum(mPeople.Text, parseOk)
    If peopleValue <= 0 Then peopleValue = 1
    If peopleValue > 0 Then mSetupPeople.Text = NumToText(peopleValue)
    mSettingSetupDefault = False
End Sub

Private Sub mAfterChk_Click()
    Dim isOn As Boolean
    isOn = (mAfterChk.Value = True)
    mAfterCombo.Enabled = isOn
    mDay.Enabled = Not isOn
    mMon.Enabled = Not isOn
    mYear.Enabled = Not isOn
    mHour.Enabled = Not isOn
    mMin.Enabled = Not isOn
    If isOn Then
        If mAfterCombo.ListIndex < 0 And mAfterCombo.ListCount > 0 Then mAfterCombo.ListIndex = 0
    End If
End Sub

Private Sub mQty_Change()
    NormalizeNumBox mQty
End Sub

Private Sub mPeople_Change()
    NormalizeNumBox mPeople
    If Not mFilling And Not mSetupManual Then UpdateSetupDefaults
End Sub

Private Sub mSpeed_Change()
    NormalizeNumBox mSpeed
End Sub

Private Sub mStreams_Change()
    NormalizeNumBox mStreams
End Sub

' Список процессов начиная с сегодняшнего дня, по возрастанию времени
Private Sub FillAfterCombo()
    Dim ws As Worksheet, r As Long, last As Long, n As Long, i As Long, j As Long
    Dim rows() As Long, keys() As Double, tmpR As Long, tmpK As Double
    Dim v As Variant, st As Date, sid As String, sord As String, includeRow As Boolean

    mAfterCombo.Clear
    ReDim mAfterRows(1 To 1)
    Set ws = ShByName(SH_PROC)
    If ws Is Nothing Then Exit Sub
    last = LastProcRow(ws)
    If last < 4 Then Exit Sub

    ReDim rows(1 To last - 3)
    ReDim keys(1 To last - 3)
    For r = 4 To last
        If r <> gProcEditRow Then
            If HasVal(ws.Cells(r, 4).Value) And HasVal(ws.Cells(r, 5).Value) Then
                v = ws.Cells(r, 8).Value
                st = 0
                If IsDate(v) Then
                    st = CDate(v)
                ElseIf IsNumeric(v) Then
                    If CDbl(v) > 1000 Then st = CDate(CDbl(v))
                End If
                If st >= Date Then
                    includeRow = False
                    If mLine.ListIndex < 0 Then
                        includeRow = True
                    ElseIf mLine.ListIndex + 1 <= UBound(mLineCodes) Then
                        includeRow = (NormCode(CStr(ws.Cells(r, 4).Value)) = _
                                      NormCode(mLineCodes(mLine.ListIndex + 1)))
                    End If
                    If includeRow Then
                        n = n + 1
                        rows(n) = r
                        keys(n) = CDbl(st)
                    End If
                End If
            End If
        End If
    Next r
    If n = 0 Then Exit Sub

    For i = 2 To n
        tmpR = rows(i)
        tmpK = keys(i)
        j = i - 1
        Do While j >= 1
            If keys(j) > tmpK Then
                rows(j + 1) = rows(j)
                keys(j + 1) = keys(j)
                j = j - 1
            Else
                Exit Do
            End If
        Loop
        rows(j + 1) = tmpR
        keys(j + 1) = tmpK
    Next i

    ReDim mAfterRows(1 To n)
    For i = 1 To n
        r = rows(i)
        mAfterRows(i) = r
        sid = Trim$(CStr(ws.Cells(r, 1).Value))
        sord = Trim$(CStr(ws.Cells(r, 2).Value))
        If Len(sid) = 0 Then sid = "стр. " & r
        If Len(sord) > 0 Then sid = sid & " (заказ " & sord & ")"
        mAfterCombo.AddItem sid & " — " & Format$(CDate(keys(i)), "dd.mm hh:mm")
    Next i
End Sub

Private Sub mFilterReset_Click()
    mFilling = True
    mFilterWidthMin.Text = ""
    mFilterWidthMax.Text = ""
    mFilterThickMin.Text = ""
    mFilterThickMax.Text = ""
    mFilterView.ListIndex = 0
    mFilterMark.ListIndex = 0
    mFilling = False
    UpdateProductFilter
End Sub

' Сменили продукт — оставляем в списке линий только линии его типа
' и подставляем «Люди», «Скорость», «Ручьи», «Ед.» из карточки продукта
Private Sub mProd_Change()
    On Error Resume Next
    If mFilling Then Exit Sub
    Dim keep As String, pr As ProdRec
    If mProd.ListIndex >= 0 Then
        keep = ""
        If Len(mLastProd) > 0 Then
            If CheckProcPair(mLastProd, mProdCodes(mProd.ListIndex + 1)) = "" Then keep = mLastProd
        End If
        mLastProd = mProdCodes(mProd.ListIndex + 1)
        FillLineCombo keep

        pr = GetProduct(mLastProd)
        If pr.speed > 0 Then mSpeed.Text = NumToText(pr.speed) Else mSpeed.Text = ""
        If pr.People > 0 Then mPeople.Text = NumToText(pr.People) Else mPeople.Text = ""
        If pr.streams > 0 Then mStreams.Text = NumToText(pr.streams) Else mStreams.Text = ""
        If Len(Trim$(pr.Unit)) > 0 Then mUnit.Text = Trim$(pr.Unit)
        mSetupManual = False
        UpdateSetupDefaults
    End If
    On Error GoTo 0
End Sub

' ---------- заполнение при изменении ----------

Private Sub LoadRow(ByVal r As Long)
    Dim ws As Worksheet, v As Variant, dt As Date
    Set ws = ShByName(SH_PROC)
    If ws Is Nothing Then Exit Sub

    mFilling = True
    mOrder.Text = CStr(ws.Cells(r, 2).Value)
    mClient.Text = CStr(ws.Cells(r, 3).Value)
    mProd.ListIndex = FindCode(mProdCodes, CStr(ws.Cells(r, 5).Value))
    If mProd.ListIndex >= 0 Then mLastProd = mProdCodes(mProd.ListIndex + 1)
    FillLineCombo CStr(ws.Cells(r, 4).Value)
    mQty.Text = NumToText(ws.Cells(r, 6).Value)
    mUnit.Text = CStr(ws.Cells(r, 7).Value)
    If Len(Trim$(mUnit.Text)) = 0 Then mUnit.Text = "м"
    mPeople.Text = NumToText(ws.Cells(r, 9).Value)
    mSpeed.Text = NumToText(ws.Cells(r, 10).Value)
    mStreams.Text = NumToText(ws.Cells(r, 11).Value)
    mNote.Text = CStr(ws.Cells(r, 13).Value)
    mSetupBefore.Value = (AsLng(ws.Cells(r, 18).Value) > 0)
    mSetupAfter.Value = (AsLng(ws.Cells(r, 19).Value) > 0)
    If AsLng(ws.Cells(r, 18).Value) > 0 Then
        mSetupMin.Text = CStr(AsLng(ws.Cells(r, 18).Value))
    ElseIf AsLng(ws.Cells(r, 19).Value) > 0 Then
        mSetupMin.Text = CStr(AsLng(ws.Cells(r, 19).Value))
    End If
    If AsDbl(ws.Cells(r, 20).Value) > 0 Then mSetupPeople.Text = NumToText(ws.Cells(r, 20).Value)
    mSetupManual = (AsDbl(ws.Cells(r, 20).Value) > 0)
    mFilling = False
    If (mSetupBefore.Value Or mSetupAfter.Value) And Len(Trim$(mSetupPeople.Text)) = 0 Then EnsureSetupPeopleDefault

    v = ws.Cells(r, 8).Value
    If IsDate(v) Then
        dt = CDate(v)
    ElseIf IsNumeric(v) Then
        If CDbl(v) > 1000 Then dt = CDate(CDbl(v)) Else dt = DefaultStart()
    Else
        dt = DefaultStart()
    End If
    SetDateCombos dt

    Dim idx As Long
    idx = ProcColorIndex(r)
    If idx = 0 Then idx = RandomColorIndex()
    mColor.ListIndex = CInt(idx) - 1
End Sub

Private Function FindCode(ByRef arr() As String, ByVal code As String) As Long
    Dim i As Long
    FindCode = -1
    code = NormCode(code)
    For i = LBound(arr) To UBound(arr)
        If NormCode(arr(i)) = code Then
            FindCode = i - 1
            Exit Function
        End If
    Next i
End Function

Private Function NumToText(ByVal v As Variant) As String
    Dim d As Double
    If Not HasVal(v) Then Exit Function
    If Not IsNumeric(v) Then Exit Function
    d = CDbl(v)
    If Abs(d - Int(d)) < 0.000001 Then
        NumToText = Format$(d, "0")
    Else
        NumToText = Format$(d, "0.0#")
        NumToText = Replace(NumToText, ",", ".")
    End If
End Function

Private Function DefaultStart() As Date
    DefaultStart = Date + TimeSerial(8, 0, 0)
End Function

Private Sub SetDefaultDate()
    SetDateCombos DefaultStart()
End Sub

Private Sub SetDateCombos(ByVal dt As Date)
    mDay.Value = CStr(Day(dt))
    mMon.Value = CStr(Month(dt))
    mYear.Value = CStr(Year(dt))
    mHour.Value = Format$(Hour(dt), "00")
    mMin.Value = Format$((Minute(dt) \ 15) * 15, "00")
End Sub

' ---------- действия ----------

Private Sub mColor_Change()
    Dim idx As Long
    On Error Resume Next
    idx = CLng(mColor.Value)
    If idx >= 1 And idx <= PaletteSize() Then
        mPrev.BackColor = PaletteColor(idx)
        UpdatePaletteSelection idx
    End If
    On Error GoTo 0
End Sub

' Compact clickable palette; the hidden combo keeps the existing numeric palette index contract.
Private Sub BuildColorPalette()
    Dim i As Long, btn As MSForms.CommandButton, hook As clsPaletteButton
    Set mPaletteItems = New Collection
    For i = 1 To PaletteSize()
        Set btn = Me.Controls.Add("Forms.CommandButton.1", "cmdColor" & Format$(i, "00"), True)
        btn.Left = 10 + ((i - 1) Mod 10) * 12
        btn.Top = 242 + ((i - 1) \ 10) * 16
        btn.Width = 10
        btn.Height = 13
        btn.Caption = ""
        btn.BackColor = PaletteColor(i)
        btn.ControlTipText = "Цвет " & CStr(i)
        Set hook = New clsPaletteButton
        hook.Bind btn, Me, i
        mPaletteItems.Add hook
    Next i
End Sub

Public Sub PaletteSelected(ByVal idx As Long)
    If idx < 1 Or idx > PaletteSize() Then Exit Sub
    If mColor.ListIndex <> idx - 1 Then mColor.ListIndex = idx - 1
    mPrev.BackColor = PaletteColor(idx)
    UpdatePaletteSelection idx
End Sub

Private Sub UpdatePaletteSelection(ByVal selectedIndex As Long)
    Dim i As Long
    For i = 1 To PaletteSize()
        Me.Controls("cmdColor" & Format$(i, "00")).Caption = ""
    Next i
    Me.Controls("cmdColor" & Format$(selectedIndex, "00")).Caption = "X"
    Me.Controls("cmdColor" & Format$(selectedIndex, "00")).Font.Bold = True
    Me.Controls("cmdColor" & Format$(selectedIndex, "00")).ForeColor = TextColorFor(PaletteColor(selectedIndex))
End Sub

Private Sub mSave_Click()
    SaveProc
End Sub

' Вынесено отдельно, чтобы можно было проверить сохранение без нажатия кнопки
Public Sub SaveProc()
    Dim ws As Worksheet, r As Long, dt As Date
    Dim qty As Double, idx As Long, ok As Boolean
    Dim pr As ProdRec, lr As LineRec
    Dim spd As Double, strm As Double, dur As Long
    Dim smin As Double, aStart As Date, aEnd As Date, conf As String
    Dim setupRaw As Double, setupBefore As Long, setupAfter As Long, setupPeople As Double
    Dim setupOk As Boolean, setupPeopleOk As Boolean
    ' Завершённый процесс: меняем только примечание (M), без пересчёта
    If mCommentOnly Then
        If gProcEditRow < 4 Then Exit Sub
        Set ws = ShByName(SH_PROC)
        If ws Is Nothing Then Exit Sub
        On Error GoTo EH
        Application.ScreenUpdating = False
        ws.Cells(gProcEditRow, 13).Value = Trim$(mNote.Text)
        DrawGantt
        Application.ScreenUpdating = True
        Unload Me
        Exit Sub
    End If

    If mLine.ListIndex < 0 Or mProd.ListIndex < 0 Then GoTo Bad
    qty = ParseNum(mQty.Text, ok)
    If Not ok Then GoTo Bad
    If qty <= 0 Then GoTo Bad

    Set ws = ShByName(SH_PROC)
    If ws Is Nothing Then Exit Sub

    If mAfterChk.Value = True Then
        If mAfterCombo.ListIndex < 0 Then
            MsgBox "Выберите процесс, после которого нужно поставить новый.", vbExclamation, "Процесс"
            Exit Sub
        End If
        dt = ProcEndAtRow(ws, mAfterRows(mAfterCombo.ListIndex + 1))
        If dt = 0 Then
            MsgBox "Не удалось определить конец выбранного процесса.", vbExclamation, "Процесс"
            Exit Sub
        End If
    Else
        If Not MakeDate(dt) Then GoTo Bad
    End If

    ' --- параметры переналадки
    setupRaw = ParseNum(mSetupMin.Text, setupOk)
    If Not setupOk Or setupRaw <= 0 Then setupRaw = 30
    setupRaw = RoundUpTo(setupRaw, StepMinutes())
    If mSetupBefore.Value = True Then setupBefore = CLng(setupRaw)
    If mSetupAfter.Value = True Then setupAfter = CLng(setupRaw)
    setupPeople = ParseNum(mSetupPeople.Text, setupPeopleOk)
    If (setupBefore > 0 Or setupAfter > 0) And (Not setupPeopleOk Or setupPeople <= 0) Then
        MsgBox "Укажите положительное число людей для переналадки.", vbExclamation, "Процесс"
        Exit Sub
    End If

    ' --- предварительная проверка пересечения по времени
    pr = GetProduct(mProdCodes(mProd.ListIndex + 1))
    lr = GetLine(mLineCodes(mLine.ListIndex + 1))
    spd = ParseNum(mSpeed.Text, ok)
    If Not ok Or spd <= 0 Then spd = pr.speed
    If spd <= 0 Then spd = lr.speed
    strm = ParseNum(mStreams.Text, ok)
    If Not ok Or strm <= 0 Then strm = pr.streams
    If strm <= 0 Then strm = lr.streams
    dur = CalcProcDur(qty, spd, strm)
    If dur > 0 Then
        smin = (CDbl(dt) - CDbl(HorizonStart())) * 1440#
        smin = RoundUpTo(smin, StepMinutes())
        aStart = CDate(CDbl(HorizonStart()) + smin / 1440#)
        aEnd = CDate(CDbl(HorizonStart()) + (smin + setupBefore + dur + setupAfter) / 1440#)
        conf = ProcConflicts(mLineCodes(mLine.ListIndex + 1), lr.shop, aStart, aEnd, _
                             IIf(gProcEditRow > 0, gProcEditRow, 0))
        If Len(conf) > 0 Then
            If MsgBox("Новый процесс пересекается по времени с другими процессами линии " & _
                      mLineCodes(mLine.ListIndex + 1) & ":" & vbCrLf & vbCrLf & conf & vbCrLf & vbCrLf & _
                      "Всё равно сохранить? Если нет — измените начало или включите «Начать после процесса».", _
                      vbQuestion + vbYesNo, "Пересечение процессов") <> vbYes Then Exit Sub
        End If
    End If

    If gProcEditRow > 0 Then
        r = gProcEditRow
    Else
        r = LastProcRow(ws) + 1
        If r < 4 Then r = 4
    End If

    Application.ScreenUpdating = False
    Application.EnableEvents = False

    ws.Cells(r, 2).Value = Trim$(mOrder.Text)
    ws.Cells(r, 3).Value = Trim$(mClient.Text)
    ws.Cells(r, 4).Value = mLineCodes(mLine.ListIndex + 1)
    ws.Cells(r, 5).Value = mProdCodes(mProd.ListIndex + 1)
    ws.Cells(r, 6).Value = qty
    If Len(Trim$(mUnit.Text)) > 0 Then
        ws.Cells(r, 7).Value = Trim$(mUnit.Text)
    Else
        ws.Cells(r, 7).Value = "м"
    End If
    ws.Cells(r, 8).Value = dt
    ws.Range(ws.Cells(r, 9), ws.Cells(r, 11)).ClearContents
    PutNum ws.Cells(r, 9), mPeople.Text
    PutNum ws.Cells(r, 10), mSpeed.Text
    PutNum ws.Cells(r, 11), mStreams.Text
    ws.Cells(r, 13).Value = Trim$(mNote.Text)
    If setupBefore > 0 Then
        ws.Cells(r, 18).Value = setupBefore
    Else
        ws.Cells(r, 18).ClearContents
    End If
    If setupAfter > 0 Then
        ws.Cells(r, 19).Value = setupAfter
    Else
        ws.Cells(r, 19).ClearContents
    End If
    If setupBefore > 0 Or setupAfter > 0 Then
        ws.Cells(r, 20).Value = setupPeople
    Else
        ws.Cells(r, 20).ClearContents
    End If

    If mColor.ListIndex >= 0 Then
        idx = mColor.ListIndex + 1
    Else
        idx = RandomColorIndex()
    End If
    EnsureProcId r
    ApplyProcColor r, idx

    ' старые результаты этой строки больше не верны
    ws.Range(ws.Cells(r, 14), ws.Cells(r, 17)).ClearContents
    ws.Cells(r, 8).NumberFormat = "dd.mm.yyyy hh:mm"
    ws.Cells(r, 6).NumberFormat = "0"
    ws.Cells(r, 9).NumberFormat = "0.0#"
    ws.Cells(r, 10).NumberFormat = "0.0#"
    ws.Cells(r, 11).NumberFormat = "0.0#"
    ws.Cells(r, 14).NumberFormat = "0.00"
    ws.Cells(r, 15).NumberFormat = "dd.mm.yyyy hh:mm"
    ws.Cells(r, 17).WrapText = True

    Application.EnableEvents = True
    Application.ScreenUpdating = True

    ws.Activate
    ws.Cells(r, 1).Select

    If mAuto.Value = True Then
        RunAll
        ShByName(SH_GANTT).Activate
    End If
    Unload Me
    Exit Sub

Bad:
    MsgBox "Проверьте линию, продукт, количество и дату.", vbExclamation, "Процесс"
    Exit Sub
EH:
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    MsgBox "Не удалось сохранить процесс: " & Err.Description, vbExclamation, "Процесс"
End Sub

Private Sub mCancel_Click()
    Unload Me
End Sub

' ---------- числа и дата ----------

' Запятая в числе сразу превращается в точку
Private Sub NormalizeNumBox(ByRef tb As MSForms.TextBox)
    Dim s As String
    If mNormalizing Then Exit Sub
    If tb Is Nothing Then Exit Sub
    If InStr(1, tb.Text, ",") = 0 Then Exit Sub
    s = Replace(tb.Text, ",", ".")
    mNormalizing = True
    tb.Text = s
    tb.SelStart = Len(s)
    mNormalizing = False
End Sub

Private Function ParseNum(ByVal s As String, ByRef ok As Boolean) As Double
    Dim t As String
    ok = False
    t = Replace(Trim$(s), " ", "")
    t = Replace(t, ",", ".")
    If Len(t) = 0 Then Exit Function
    ParseNum = Val(t)
    ok = (ParseNum > 0)
End Function

Private Sub PutNum(ByVal cell As Range, ByVal s As String)
    Dim ok As Boolean, d As Double
    d = ParseNum(s, ok)
    If ok Then
        cell.Value = d
    Else
        cell.ClearContents
    End If
End Sub

Private Function MakeDate(ByRef dt As Date) As Boolean
    Dim y As Long, m As Long, d As Long, hh As Long, mi As Long
    On Error GoTo Bad
    y = CLng(mYear.Value)
    m = CLng(mMon.Value)
    d = CLng(mDay.Value)
    hh = CLng(mHour.Value)
    mi = CLng(mMin.Value)
    If y < 2000 Or y > 2100 Then Exit Function
    If m < 1 Or m > 12 Then Exit Function
    If d < 1 Or d > Day(DateSerial(y, m + 1, 0)) Then Exit Function
    dt = DateSerial(y, m, d) + TimeSerial(hh, mi, 0)
    MakeDate = True
    Exit Function
Bad:
End Function



