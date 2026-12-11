Option Explicit

' При вводе праздника сразу перекрашиваем «График» и (если он уже нарисован) «Гант»
Private Sub Worksheet_Change(ByVal Target As Range)
    On Error GoTo EH
    If Target Is Nothing Then Exit Sub
    If Target.Cells.CountLarge > 200 Then Exit Sub
    Dim touched As Boolean, c As Range
    For Each c In Target.Cells
        If c.Row >= 4 And c.Column = 1 Then touched = True
    Next c
    If Not touched Then Exit Sub

    Application.EnableEvents = False
    ResetHolidays
    RepaintRoster
    Application.EnableEvents = True

    RefreshGanttIfDrawn
    Exit Sub
EH:
    Application.EnableEvents = True
End Sub
