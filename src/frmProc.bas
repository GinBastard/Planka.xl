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

Private mOrder As MSForms.TextBox
Private mClient As MSForms.TextBox
Private WithEvents mLine As MSForms.ComboBox
Private WithEvents mProd As MSForms.ComboBox
Private mQty As MSForms.TextBox
Private mUnit As MSForms.TextBox
Private mPeople As MSForms.TextBox
Private mSpeed As MSForms.TextBox
Private mStreams As MSForms.TextBox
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

Private Sub UserForm_Initialize()
    Dim i As Long, markParts() As String, mi As Long

    Me.Caption = IIf(gProcEditRow > 0, "Изменить процесс", "Новый процесс")
    Me.Width = 610
    Me.Height = 405
    mFilling = True

    MakeLabel "Заказ", 10, 8, 90
    Set mOrder = MakeText("tbOrder", 10, 24, 100)
    MakeLabel "Клиент", 118, 8, 120
    Set mClient = MakeText("tbClient", 118, 24, 300)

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
    mFilterCount.Width = 70
    mFilterCount.Height = 14
    mFilterCount.Font.Size = 8

    MakeLabel "Продукт", 10, 88, 80
    Set mProd = MakeCombo("cboProd", 10, 104, 280)
    MakeLabel "Линия (только подходящего типа)", 300, 88, 280
    Set mLine = MakeCombo("cboLine", 300, 104, 280)

    MakeLabel "Кол-во", 10, 128, 60
    Set mQty = MakeText("tbQty", 10, 144, 78)
    MakeLabel "Ед.", 96, 128, 34
    Set mUnit = MakeText("tbUnit", 96, 144, 40)
    mUnit.Text = "м"
    MakeLabel "Люди", 144, 128, 40
    Set mPeople = MakeText("tbPeople", 144, 144, 36)
    MakeLabel "Скорость", 188, 128, 60
    Set mSpeed = MakeText("tbSpeed", 188, 144, 48)
    MakeLabel "Ручьи", 244, 128, 40
    Set mStreams = MakeText("tbStreams", 244, 144, 36)

    MakeLabel "Начало (день / месяц / год, час : мин)", 10, 168, 300
    Set mDay = MakeCombo("cboDay", 10, 184, 42)
    Set mMon = MakeCombo("cboMon", 58, 184, 56)
    Set mYear = MakeCombo("cboYear", 120, 184, 66)
    Set mHour = MakeCombo("cboHour", 196, 184, 44)
    Set mMin = MakeCombo("cboMin", 246, 184, 50)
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

    MakeLabel "Цвет", 10, 216, 40
    Set mColor = MakeCombo("cboColor", 10, 232, 54)
    For i = 1 To PaletteSize()
        mColor.AddItem CStr(i)
    Next i
    Set mPrev = Me.Controls.Add("Forms.Label.1", "lblPrev", True)
    mPrev.Left = 70: mPrev.Top = 232: mPrev.Width = 36: mPrev.Height = 17
    mPrev.BorderStyle = 1
    MakeLabel "Примечание", 118, 216, 80
    Set mNote = MakeText("tbNote", 118, 232, 360)

    Set mAuto = Me.Controls.Add("Forms.CheckBox.1", "chkAuto", True)
    mAuto.Left = 10: mAuto.Top = 262: mAuto.Width = 360: mAuto.Height = 16
    mAuto.Font.Size = 9
    mAuto.Caption = "Пересчитать Гант сразу после сохранения"
    mAuto.Value = False
    MakeLabel "Пустые «Люди», «Скорость», «Ручьи» берутся из продукта, затем из линии.", 10, 284, 500
    Set mSave = MakeButton("btnSave", IIf(gProcEditRow > 0, "Сохранить", "Добавить"), 10, 314, 110)
    Set mCancel = MakeButton("btnCancel", "Отмена", 128, 314, 90)

    mFilling = True
    FillProdCombo
    FillLineCombo
    mFilling = False
    If gProcEditRow > 0 Then
        LoadRow gProcEditRow
    Else
        SetDefaultDate
        mOrder.Text = NextOrderNo()
        mColor.ListIndex = CInt(RandomColorIndex()) - 1
        If mProd.ListIndex >= 0 Then mLastProd = mProdCodes(mProd.ListIndex + 1)
    End If
End Sub

' ---------- вспомогательные контролы ----------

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
        prodKind = GetProduct(mProdCodes(mProd.ListIndex + 1)).Kind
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
    Dim ws As Worksheet, r As Long, last As Long, n As Long, code As String, nm As String, mark As String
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
                    mark = Trim$(CStr(ws.Cells(r, 4).Value))
                    If Len(mark) > 0 Then nm = mark & " / " & nm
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
    ProductMatchesFilter = True
End Function

Private Function FilterNumber(ByVal s As String, ByRef ok As Boolean) As Double
    Dim t As String, sep As String
    t = Replace(Replace(Trim$(s), " ", ""), Chr$(160), "")
    t = Replace(t, ",", ".")
    sep = Application.DecimalSeparator
    If sep <> "." Then t = Replace(t, ".", sep)
    ok = IsNumeric(t)
    If ok Then FilterNumber = CDbl(t)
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
    UpdateProductFilter
End Sub

Private Sub mFilterWidthMax_Change()
    UpdateProductFilter
End Sub

Private Sub mFilterThickMin_Change()
    UpdateProductFilter
End Sub

Private Sub mFilterThickMax_Change()
    UpdateProductFilter
End Sub

Private Sub mFilterView_Change()
    UpdateProductFilter
End Sub

Private Sub mFilterMark_Change()
    UpdateProductFilter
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
        If pr.Speed > 0 Then mSpeed.Text = NumToText(pr.Speed) Else mSpeed.Text = ""
        If pr.People > 0 Then mPeople.Text = NumToText(pr.People) Else mPeople.Text = ""
        If pr.Streams > 0 Then mStreams.Text = NumToText(pr.Streams) Else mStreams.Text = ""
        If Len(Trim$(pr.Unit)) > 0 Then mUnit.Text = Trim$(pr.Unit)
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
    mFilling = False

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
        NumToText = Replace(NumToText, ".", ",")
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
    If idx >= 1 And idx <= PaletteSize() Then mPrev.BackColor = PaletteColor(idx)
    On Error GoTo 0
End Sub

Private Sub mSave_Click()
    SaveProc
End Sub

' Вынесено отдельно, чтобы можно было проверить сохранение без нажатия кнопки
Public Sub SaveProc()
    Dim ws As Worksheet, r As Long, dt As Date
    Dim qty As Double, idx As Long, ok As Boolean

    If mLine.ListIndex < 0 Or mProd.ListIndex < 0 Then GoTo Bad
    qty = ParseNum(mQty.Text, ok)
    If Not ok Then GoTo Bad
    If qty <= 0 Then GoTo Bad
    If Not MakeDate(dt) Then GoTo Bad

    Set ws = ShByName(SH_PROC)
    If ws Is Nothing Then Exit Sub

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

    If mAuto.Value = True Then RunAll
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
