Option Explicit

' При открытии листа «Гант» прокручиваем шкалу на сегодняшний день
Private Sub Worksheet_Activate()
    On Error Resume Next
    ScrollGanttToToday
    On Error GoTo 0
End Sub
