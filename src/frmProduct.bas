Option Explicit

Private WithEvents mSave As MSForms.CommandButton
Private WithEvents mCancel As MSForms.CommandButton
Private WithEvents mCopyToCode As MSForms.CommandButton
Private WithEvents mCopyToName As MSForms.CommandButton
Private WithEvents mKind As MSForms.ComboBox
Private WithEvents mView As MSForms.ComboBox
Private WithEvents mStreams As MSForms.ComboBox

Private mCode As MSForms.TextBox
Private mName As MSForms.TextBox
Private mShort As MSForms.TextBox
Private mMark As MSForms.ComboBox
Private mUnit As MSForms.TextBox
Private WithEvents mWidth As MSForms.TextBox
Private WithEvents mThick As MSForms.TextBox
Private WithEvents mInit As MSForms.TextBox
Private mCalcThick As MSForms.TextBox
Private mEdges As MSForms.CheckBox
Private WithEvents mEdgeW As MSForms.TextBox
Private mCalcWidth As MSForms.TextBox
Private WithEvents mDensity As MSForms.TextBox
Private WithEvents mSpeed As MSForms.TextBox
Private WithEvents mPeople As MSForms.TextBox
Private WithEvents mSetup As MSForms.TextBox
Private mActive As MSForms.CheckBox
Private mInfo As MSForms.Label
Private mNormalizing As Boolean

Private Sub UserForm_Initialize()
    Me.Caption = IIf(gProdEditRow > 0, "Изменить продукт", "Новый продукт")
    Me.Width = 450
    Me.Height = 400

    ' ---- код и названия
    MakeLabel "Код", 10, 8, 40
    Set mCode = MakeText("tbCode", 10, 24, 150)

    Set mCopyToCode = MakeButton("btnNameToCode", ChrW(9664), 164, 24, 20)
    mCopyToCode.Height = 16
    mCopyToCode.Font.Size = 7
    Set mCopyToName = MakeButton("btnCodeToName", ChrW(9654), 186, 24, 20)
    mCopyToName.Height = 16
    mCopyToName.Font.Size = 7

    MakeLabel "Название", 214, 8, 120
    Set mName = MakeText("tbName", 214, 24, 213)

    MakeLabel "Краткое название (для полосы Ганта)", 10, 46, 250
    Set mShort = MakeText("tbShort", 10, 62, 419)

    ' ---- марка, тип линии, вид продукции, ед. изм.
    MakeLabel "Марка / вид", 10, 86, 90
    Set mMark = MakeCombo("cboMark", 10, 102, 150)
    mMark.Style = 0
    AddMarks

    MakeLabel "Тип линии", 170, 86, 80
    Set mKind = MakeCombo("cboKind", 170, 102, 110)
    AddKinds

    MakeLabel "Вид продукции", 290, 86, 90
    Set mView = MakeCombo("cboView", 290, 102, 80)
    mView.AddItem "ПФ"
    mView.AddItem "ПЭ"
    mView.AddItem "ГП"

    MakeLabel "Ед. изм.", 380, 86, 60
    Set mUnit = MakeText("tbUnit", 380, 102, 50)

    ' ---- размеры
    MakeLabel "Плотность", 10, 126, 60
    Set mDensity = MakeText("tbDensity", 10, 142, 60)

    MakeLabel "Ширина, мм", 80, 126, 70
    Set mWidth = MakeText("tbWidth", 80, 142, 70)

    MakeLabel "Толщина, мм", 160, 126, 70
    Set mThick = MakeText("tbThick", 160, 142, 70)

    MakeLabel "Нач. толщ., мм", 240, 126, 80
    Set mInit = MakeText("tbInit", 240, 142, 80)

    MakeLabel "Расч. толщ., мм", 330, 126, 90
    Set mCalcThick = MakeText("tbCalcThick", 330, 142, 80)
    mCalcThick.Locked = True
    mCalcThick.BackColor = RGB(242, 242, 242)

    ' ---- кромки
    Set mEdges = Me.Controls.Add("Forms.CheckBox.1", "chkEdges", True)
    mEdges.Left = 10
    mEdges.Top = 174
    mEdges.Width = 80
    mEdges.Height = 16
    mEdges.Font.Size = 9
    mEdges.Caption = "Кромки"
    mEdges.Value = True

    MakeLabel "Кромка, мм", 100, 166, 70
    Set mEdgeW = MakeText("tbEdgeW", 100, 182, 70)

    MakeLabel "Ручьи", 180, 166, 50
    Set mStreams = MakeCombo("cboStreams", 180, 182, 50)
    Dim i As Long
    For i = 1 To 20
        mStreams.AddItem CStr(i)
    Next i

    MakeLabel "Расч. ширина, мм", 240, 166, 90
    Set mCalcWidth = MakeText("tbCalcWidth", 240, 182, 80)
    mCalcWidth.Locked = True
    mCalcWidth.BackColor = RGB(242, 242, 242)

    ' ---- технология
    MakeLabel "Скорость, ед/мин", 10, 206, 82
    Set mSpeed = MakeText("tbSpeed", 10, 222, 82)

    MakeLabel "Люди", 100, 206, 60
    Set mPeople = MakeText("tbPeople", 100, 222, 60)

    MakeLabel "Наладка, мин", 170, 206, 68
    Set mSetup = MakeText("tbSetup", 170, 222, 60)

    ' ---- активен
    Set mActive = Me.Controls.Add("Forms.CheckBox.1", "chkActive", True)
    mActive.Left = 240
    mActive.Top = 224
    mActive.Width = 90
    mActive.Height = 16
    mActive.Font.Size = 9
    mActive.Caption = "Активен"
    mActive.Value = True

    ' ---- подсказка
    Set mInfo = Me.Controls.Add("Forms.Label.1", "lblInfo", True)
    mInfo.Left = 10
    mInfo.Top = 252
    mInfo.Width = 480
    mInfo.Height = 48
    mInfo.Font.Size = 8
    mInfo.Caption = "Марка — из справочника «Конфигураторы»; можно ввести новую, она сохранится в справочник." & vbCrLf & _
                    "Расчётная толщина = толщина продукции - начальная толщина (слой адгезива)." & vbCrLf & _
                    "Расчётная ширина = ширина + кромка x 2 (1 ручей) или (ширина x ручьи + кромка x 2) / ручьи."

    ' ---- кнопки
    Set mSave = MakeButton("btnSave", IIf(gProdEditRow > 0, "Сохранить", "Добавить"), 10, 308, 110)
    Set mCancel = MakeButton("btnCancel", "Отмена", 128, 308, 90)

    If gProdEditRow > 0 Then
        LoadRow gProdEditRow
    ElseIf gProdBaseRow > 0 Then
        LoadRow gProdBaseRow
        mCode.Text = ""
        Me.Caption = "Новый продукт на основе имеющегося"
        MakeLabel "Код нового продукта обязателен и не должен совпадать с существующими.", 10, 340, 470
    Else
        mKind.ListIndex = -1
        mView.ListIndex = -1
        mUnit.Text = "м"
        mEdges.Value = True
        mEdgeW.Text = "25"
        mStreams.ListIndex = 0
        mActive.Value = True
    End If
    ApplyPresets
    If Len(Trim$(mEdgeW.Text)) = 0 And mEdges.Value = True Then mEdgeW.Text = "25"
    Recalc
End Sub

' Вид и марка, выбранные в фильтре формы процесса, переносятся в новый продукт
Private Sub ApplyPresets()
    Dim v As String, k As String
    v = Trim$(gProdPresetView)
    k = Trim$(gProdPresetMark)
    Dim kindPreset As String, widthPreset As String, thickPreset As String
    kindPreset = Trim$(gProdPresetKind)
    widthPreset = Trim$(gProdPresetWidth)
    thickPreset = Trim$(gProdPresetThick)
    gProdPresetView = ""
    gProdPresetMark = ""
    gProdPresetKind = ""
    gProdPresetWidth = ""
    gProdPresetThick = ""
    If gProdEditRow > 0 Or gProdBaseRow > 0 Then Exit Sub
    If Len(v) > 0 Then mView.Text = v
    If Len(k) > 0 Then mMark.Text = k
    If Len(kindPreset) > 0 Then mKind.Text = kindPreset
    If Len(widthPreset) > 0 Then mWidth.Text = widthPreset
    If Len(thickPreset) > 0 Then mThick.Text = thickPreset
End Sub

' ---------- вспомогательные контролы ----------

Private Sub AddKinds()
    Dim parts() As String, i As Long
    parts = Split(KindList(), ",")
    For i = LBound(parts) To UBound(parts)
        If Len(Trim$(parts(i))) > 0 Then mKind.AddItem Trim$(parts(i))
    Next i
End Sub

Private Sub AddMarks()
    Dim parts() As String, i As Long
    parts = Split(MarkList(), ",")
    For i = LBound(parts) To UBound(parts)
        If Len(Trim$(parts(i))) > 0 Then mMark.AddItem Trim$(parts(i))
    Next i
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

' ---------- заполнение ----------

' Колонки «Продуктов»: 1 Код, 2 Название, 3 Краткое, 4 Марка,
' 5 Тип линии, 6 Вид, 7 Ед., 8 Ширина, 9 Толщина, 10 Нач. толщ., 11 Расч. толщ.,
' 12 Кромки, 13 Кромка мм, 14 Ручьи, 15 Расч. ширина, 16 Плотность,
' 17 Скорость, 18 Люди, 19 Наладка, 20 Активен
Private Sub LoadRow(ByVal r As Long)
    Dim ws As Worksheet, i As Long
    Set ws = ShByName(SH_PROD)
    If ws Is Nothing Then Exit Sub
    If r < 4 Then Exit Sub
    If Len(NormCode(CStr(ws.Cells(r, 1).Value))) = 0 Then Exit Sub

    mCode.Text = CStr(ws.Cells(r, 1).Value)
    mName.Text = CStr(ws.Cells(r, 2).Value)
    mShort.Text = CStr(ws.Cells(r, 3).Value)
    mMark.Text = CStr(ws.Cells(r, 4).Value)
    mKind.Text = CStr(ws.Cells(r, 5).Value)
    mView.Text = CStr(ws.Cells(r, 6).Value)
    mUnit.Text = CStr(ws.Cells(r, 7).Value)
    mWidth.Text = NumToText(ws.Cells(r, 8).Value)
    mThick.Text = NumToText(ws.Cells(r, 9).Value)
    mInit.Text = NumToText(ws.Cells(r, 10).Value)
    mEdges.Value = (NormCode(CStr(ws.Cells(r, 12).Value)) <> "НЕТ")
    mEdgeW.Text = NumToText(ws.Cells(r, 13).Value)
    If HasVal(ws.Cells(r, 14).Value) Then
        i = CInt(AsDbl(ws.Cells(r, 14).Value, 1))
        If i >= 1 And i <= 20 Then mStreams.ListIndex = i - 1
    End If
    mDensity.Text = NumToText(ws.Cells(r, 16).Value)
    mSpeed.Text = NumToText(ws.Cells(r, 17).Value)
    mPeople.Text = NumToText(ws.Cells(r, 18).Value)
    mSetup.Text = NumToText(ws.Cells(r, 19).Value)
    mActive.Value = (NormCode(CStr(ws.Cells(r, 20).Value)) <> "НЕТ")
End Sub

' ---------- расчёт ----------

Private Sub Recalc()
    Dim ok As Boolean, w As Double, th As Double, init As Double, ew As Double, n As Double
    w = ParseNumKeep(mWidth.Text, ok)
    th = ParseNumKeep(mThick.Text, ok)
    init = ParseNumKeep(mInit.Text, ok)
    ew = ParseNumKeep(mEdgeW.Text, ok)
    n = 1
    If mStreams.ListIndex >= 0 Then n = AsDbl(mStreams.Text, 1)
    If n < 1 Then n = 1

    If th > 0 Then
        mCalcThick.Text = NumToText(ProdCalcThick(th, init))
    Else
        mCalcThick.Text = ""
    End If
    If w > 0 Then
        mCalcWidth.Text = NumToText(ProdCalcWidth(w, n, (mEdges.Value = True), ew))
    Else
        mCalcWidth.Text = ""
    End If
    mEdgeW.Enabled = (mEdges.Value = True)
    If mEdges.Value = True And ParseNumKeep(mEdgeW.Text, ok) <= 0 Then mEdgeW.Text = "25"
End Sub

Private Sub mEdges_Click()
    Recalc
End Sub

Private Sub mWidth_Change()
    NormalizeNumBox mWidth
    Recalc
End Sub

Private Sub mThick_Change()
    NormalizeNumBox mThick
    Recalc
End Sub

Private Sub mInit_Change()
    NormalizeNumBox mInit
    Recalc
End Sub

' Пересчитать расчётную толщину сразу, как только ушли из поля «Нач. толщина»
Private Sub mInit_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    Recalc
End Sub

Private Sub mCopyToCode_Click()
    CopyNameToCode
End Sub

' Обёртка для проверки: имя -> код с префиксом вида продукции
Public Sub CopyNameToCode()
    Dim v As String
    v = Trim$(mView.Text)
    If Len(v) > 0 Then
        mCode.Text = v & " " & Trim$(mName.Text)
    Else
        mCode.Text = Trim$(mName.Text)
    End If
End Sub

Private Sub mCopyToName_Click()
    Dim t As String
    t = Trim$(mCode.Text)
    mName.Text = t
    mShort.Text = t
End Sub

Private Sub mEdgeW_Change()
    NormalizeNumBox mEdgeW
    Recalc
End Sub

Private Sub mDensity_Change()
    NormalizeNumBox mDensity
End Sub

Private Sub mSpeed_Change()
    NormalizeNumBox mSpeed
End Sub

Private Sub mPeople_Change()
    NormalizeNumBox mPeople
End Sub

Private Sub mSetup_Change()
    NormalizeNumBox mSetup
End Sub

Private Sub mStreams_Change()
    Recalc
End Sub

' ---------- сохранение ----------

Private Sub mSave_Click()
    SaveProduct
End Sub

Public Sub SaveProduct()
    Dim ws As Worksheet, r As Long, ok As Boolean
    Dim code As String, nm As String, shrt As String, mk As String, kind As String, pv As String, un As String
    Dim w As Double, th As Double, init As Double, ew As Double, n As Double
    Dim dens As Double, spd As Double, ppl As Double, setup As Double
    Dim dup As String

    code = Trim$(mCode.Text)
    nm = Trim$(mName.Text)
    shrt = Trim$(mShort.Text)
    mk = Trim$(mMark.Text)
    kind = Trim$(mKind.Text)
    pv = Trim$(mView.Text)
    un = Trim$(mUnit.Text)
    If Len(un) = 0 Then un = "м"

    w = ParseNumKeep(mWidth.Text, ok)
    th = ParseNumKeep(mThick.Text, ok)
    init = ParseNumKeep(mInit.Text, ok)
    ew = ParseNumKeep(mEdgeW.Text, ok)
    n = 1
    If mStreams.ListIndex >= 0 Then n = AsDbl(mStreams.Text, 1)
    dens = ParseNumKeep(mDensity.Text, ok)
    spd = ParseNumKeep(mSpeed.Text, ok)
    ppl = ParseNumKeep(mPeople.Text, ok)
    setup = ParseNumKeep(mSetup.Text, ok)

    If Len(code) = 0 Then GoTo Bad
    If Len(nm) = 0 Then GoTo Bad
    If Len(shrt) = 0 Then shrt = nm
    If w <= 0 Or th <= 0 Then GoTo Bad
    If Len(kind) = 0 Then GoTo Bad

    Set ws = ShByName(SH_PROD)
    If ws Is Nothing Then Exit Sub

    If gProdEditRow > 0 Then
        r = gProdEditRow
    Else
        r = LastRowOf(ws, 1) + 1
        If r < 4 Then r = 4
    End If

    ' дубли: код уникален; полный дубль — совпали код, название, краткое, ширина и толщина
    dup = FindDuplicate(ws, r, code, nm, shrt, w, th)
    If Len(dup) > 0 Then
        MsgBox dup, vbExclamation, "Продукт"
        Exit Sub
    End If

    Application.ScreenUpdating = False
    Application.EnableEvents = False

    With ws
        .Cells(r, 1).Value = code
        .Cells(r, 2).Value = nm
        .Cells(r, 3).Value = shrt
        .Cells(r, 4).Value = mk
        .Cells(r, 5).Value = kind
        .Cells(r, 6).Value = pv
        .Cells(r, 7).Value = un
        .Cells(r, 8).Value = w
        .Cells(r, 9).Value = th
        .Cells(r, 10).Value = init
        .Cells(r, 11).Value = ProdCalcThick(th, init)
        .Cells(r, 12).Value = IIf(mEdges.Value = True, "Да", "Нет")
        .Cells(r, 13).Value = IIf(mEdges.Value = True, ew, 0)
        .Cells(r, 14).Value = n
        .Cells(r, 15).Value = ProdCalcWidth(w, n, (mEdges.Value = True), ew)
        .Cells(r, 16).Value = dens
        If spd > 0 Then .Cells(r, 17).Value = spd
        If ppl > 0 Then .Cells(r, 18).Value = ppl
        If setup > 0 Then .Cells(r, 19).Value = setup
        .Cells(r, 20).Value = IIf(mActive.Value = True, "Да", "Нет")

        .Cells(r, 8).NumberFormat = "0.0#"
        .Cells(r, 9).NumberFormat = "0.00"
        .Cells(r, 10).NumberFormat = "0.00"
        .Cells(r, 11).NumberFormat = "0.00"
        .Cells(r, 13).NumberFormat = "0.0#"
        .Cells(r, 14).NumberFormat = "0"
        .Cells(r, 15).NumberFormat = "0.0#"
        .Cells(r, 16).NumberFormat = "0.00"
        .Range(.Cells(r, 1), .Cells(r, 20)).BorderAround xlContinuous, xlThin, , RGB(210, 210, 210)
    End With

    ' новая марка пополняет справочник «Конфигураторы»
    If Len(mk) > 0 Then EnsureMark mk

    Application.EnableEvents = True
    Application.ScreenUpdating = True

    ws.Activate
    ws.Cells(r, 1).Select
    Unload Me
    Exit Sub

Bad:
    MsgBox "Проверьте код, название, тип линии, ширину и толщину.", vbExclamation, "Продукт"
    Exit Sub
EH:
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    MsgBox "Не удалось сохранить продукт: " & Err.Description, vbExclamation, "Продукт"
End Sub

' Возвращает текст ошибки или пусто.
' Код продукта должен быть уникальным. Полный дубль (совпали название,
' краткое название, ширина и толщина) тоже не допускается.
' Одинаковые ширина и толщина у разных продуктов разрешены.
Private Function FindDuplicate(ByVal ws As Worksheet, ByVal myRow As Long, _
        ByVal code As String, ByVal nm As String, ByVal shrt As String, _
        ByVal w As Double, ByVal th As Double) As String
    Dim r As Long, last As Long
    Dim nm2 As String, sh2 As String, w2 As Double, th2 As Double
    last = LastRowOf(ws, 1)
    FindDuplicate = ""
    For r = 4 To last
        If r <> myRow Then
            If HasVal(ws.Cells(r, 1).Value) Then
                If NormCode(CStr(ws.Cells(r, 1).Value)) = NormCode(code) Then
                    FindDuplicate = "Код продукта «" & code & "» уже используется (строка " & r & ")."
                    Exit Function
                End If
                nm2 = NormCode(CStr(ws.Cells(r, 2).Value))
                sh2 = NormCode(CStr(ws.Cells(r, 3).Value))
                w2 = AsDbl(ws.Cells(r, 8).Value)
                th2 = AsDbl(ws.Cells(r, 9).Value)
                If nm2 = NormCode(nm) And sh2 = NormCode(shrt) Then
                    If Abs(w2 - w) < 0.005 And Abs(th2 - th) < 0.005 Then
                        FindDuplicate = "Такой продукт уже есть (строка " & r & "): «" & _
                                        CStr(ws.Cells(r, 2).Value) & "», ширина " & NumToText(w) & _
                                        " мм, толщина " & NumToText(th) & " мм."
                        Exit Function
                    End If
                End If
            End If
        End If
    Next r
End Function

' ---------- числа ----------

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

' 0 допускается (начальная толщина может быть 0)
Private Function ParseNumKeep(ByVal s As String, ByRef ok As Boolean) As Double
    Dim t As String
    ok = False
    t = Replace(Trim$(s), " ", "")
    t = Replace(t, Chr$(160), "")
    t = Replace(t, ",", ".")
    If Len(t) = 0 Then Exit Function
    If Not IsPlainNumber(t) Then Exit Function
    ParseNumKeep = Val(t)
    ok = True
End Function

' Проверяет число без привязки к локали: цифры, одна точка, ведущий минус.
Private Function IsPlainNumber(ByVal t As String) As Boolean
    Dim i As Long, ch As String, dots As Long, digits As Long
    If Left$(t, 1) = "-" Then t = mId$(t, 2)
    If Len(t) = 0 Then Exit Function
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
    IsPlainNumber = (digits > 0)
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

Private Sub mCancel_Click()
    Unload Me
End Sub



