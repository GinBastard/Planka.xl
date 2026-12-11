Option Explicit

Private Sub Worksheet_Change(ByVal Target As Range)
    On Error GoTo EH
    Dim c As Range, idx As Long, recolored As Boolean
    If Target Is Nothing Then Exit Sub
    If Target.Cells.CountLarge > 400 Then Exit Sub
    If Target.Row < 4 Then Exit Sub
    Application.EnableEvents = False
    Dim checkRows As Object
    Set checkRows = CreateObject("Scripting.Dictionary")
    For Each c In Target.Cells
        If c.Row >= 4 Then
            If c.Column = 4 Or c.Column = 5 Then
                EnsureProcId c.Row
                EnsureProcColor c.Row
                checkRows(CStr(c.Row)) = True
            ElseIf c.Column = 12 Then
                If HasVal(c.Value) Then
                    If IsNumeric(c.Value) Then
                        idx = CLng(Val(CStr(c.Value)))
                        If idx >= 1 And idx <= PaletteSize() Then
                            ApplyProcColor c.Row, idx
                            recolored = True
                        End If
                    End If
                End If
            End If
        End If
    Next c
    Application.EnableEvents = True

    Dim r As Variant, msg As String
    For Each r In checkRows.keys
        msg = CheckProcPair(CStr(Cells(CLng(r), 4).Value), CStr(Cells(CLng(r), 5).Value))
        If Len(msg) > 0 Then
            Cells(CLng(r), 16).Value = "Ошибка"
            Cells(CLng(r), 17).Value = msg
            Cells(CLng(r), 16).Interior.Color = RGB(255, 199, 206)
            Cells(CLng(r), 16).Font.Color = RGB(150, 0, 0)
        ElseIf CStr(Cells(CLng(r), 16).Value) = "Ошибка" Then
            Cells(CLng(r), 16).ClearContents
            Cells(CLng(r), 17).ClearContents
            Cells(CLng(r), 16).Interior.Pattern = xlNone
            Cells(CLng(r), 16).Font.Color = RGB(0, 0, 0)
        End If
    Next r

    ' сменили цвет — сразу перекрашиваем полосы, если Гант уже нарисован
    If recolored Then RedrawGanttIfDrawn
    Exit Sub
EH:
    Application.EnableEvents = True
End Sub

Private Sub RedrawGanttIfDrawn()
    If gSuppressRedraw Then Exit Sub
    On Error Resume Next
    Dim wsG As Worksheet
    Set wsG = ShByName(SH_GANTT)
    If wsG Is Nothing Then Exit Sub
    If InStr(1, CStr(wsG.Cells(1, 4).Value), "Диаграмма") > 0 Then DrawGantt
    On Error GoTo 0
End Sub

Private Sub Worksheet_BeforeDoubleClick(ByVal Target As Range, Cancel As Boolean)
    On Error Resume Next
    If Target.Cells.CountLarge <> 1 Then Exit Sub
    If Target.Row < 4 Then Exit Sub
    If Target.Column > 13 Then Exit Sub
    Cancel = True
    Target.Cells(1, 1).Select
    If Target.Column = 8 Then
        EnterDateTime
    Else
        EditProc
    End If
End Sub


' Правое меню на строке списка «Процессы».
Private Sub Worksheet_BeforeRightClick(ByVal Target As Range, Cancel As Boolean)
    On Error Resume Next
    If Target Is Nothing Then Exit Sub
    If Target.Cells.CountLarge <> 1 Then Exit Sub
    If Target.Row < 4 Then Exit Sub
    If Target.Column > 23 Then Exit Sub
    If Not HasVal(Cells(Target.Row, 4).Value) Then Exit Sub
    Cancel = True
    Target.Cells(1, 1).Select
    ShowProcListMenu Target
    On Error GoTo 0
End Sub