Option Explicit

Private Sub Workbook_Open()
    UpdatePlanningHorizon
    RunAll
    ShByName(SH_GANTT).Activate
    ScrollGanttToToday
    PaintMaterials
End Sub
