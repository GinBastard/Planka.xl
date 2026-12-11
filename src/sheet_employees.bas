Option Explicit

' Изменение статуса «Активен» сразу обновляет график и расчёт доступности.
Private Sub Worksheet_Change(ByVal Target As Range)
    On Error GoTo EH
    If Target Is Nothing Then Exit Sub
    If Target.Cells.CountLarge > 200 Then Exit Sub
    If Target.Row < 4 Or Target.Column <> 6 Then Exit Sub
    RunAll
    Exit Sub
EH:
    Application.EnableEvents = True
    MsgBox "Не удалось обновить график после изменения активности сотрудника: " & _
           Err.Description, vbExclamation, "Сотрудники"
End Sub

