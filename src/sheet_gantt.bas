Option Explicit

' При открытии листа «Гант» прокручиваем шкалу на сегодняшний день
Private Sub Worksheet_Activate()
    On Error Resume Next
    ScrollGanttToToday
    On Error GoTo 0
End Sub

Private Sub Worksheet_BeforeRightClick(ByVal Target As Range, Cancel As Boolean)
    On Error GoTo EH
    If Target Is Nothing Then Exit Sub
    If Target.Cells(1, 1).Row < 7 Then Exit Sub
    If Target.Cells(1, 1).Column < 4 Then Exit Sub
    Cancel = True
    ShowGanttContextMenu Target
    Exit Sub
EH:
    Cancel = True
    MsgBox "Не удалось обработать щелчок по Ганту: " & Err.Description, vbExclamation, "Гант"
End Sub
