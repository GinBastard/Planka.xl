Option Explicit

Private Sub Worksheet_Change(ByVal Target As Range)
    If Target Is Nothing Then Exit Sub
    If Target.Row < 4 Then Exit Sub
    If Target.Cells.Count > 5000 Then
        PaintMaterials
        Exit Sub
    End If
    NormalizeMaterials Target
    PaintMaterials
End Sub
