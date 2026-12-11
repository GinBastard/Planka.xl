Option Explicit

Private WithEvents mButton As MSForms.CommandButton
Private mOwner As Object
Private mIndex As Long

Public Sub Bind(ByVal button As MSForms.CommandButton, ByVal owner As Object, ByVal paletteIndex As Long)
    Set mButton = button
    Set mOwner = owner
    mIndex = paletteIndex
End Sub

Public Property Get Index() As Long
    Index = mIndex
End Property

Private Sub mButton_Click()
    If mOwner Is Nothing Then Exit Sub
    CallByName mOwner, "PaletteSelected", VbMethod, mIndex
End Sub
