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

' Двойной щелчок по строке сырья открывает форму правки.
Private Sub Worksheet_BeforeDoubleClick(ByVal Target As Range, Cancel As Boolean)
    On Error GoTo EH

    If Target Is Nothing Then Exit Sub
    If Target.Cells.Count > 1 Then Exit Sub
    If Target.Row < 4 Then Exit Sub
    If Len(Trim$(CStr(Me.Cells(Target.Row, 1).Value))) = 0 Then Exit Sub

    Cancel = True
    EditMaterialRow Target.Row
    Exit Sub
EH:
    Cancel = False
End Sub
