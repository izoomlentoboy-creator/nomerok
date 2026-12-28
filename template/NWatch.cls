Option Explicit
' События Word: будят слежение, если его что-то остановило.
Public WithEvents App As Application

Private Sub App_WindowSelectionChange(ByVal Sel As Selection)
    NMain.Revive
End Sub

Private Sub App_DocumentChange()
    NMain.Revive
End Sub

Private Sub App_DocumentOpen(ByVal Doc As Document)
    NMain.Forget Doc
    NMain.Revive
End Sub

Private Sub App_NewDocument(ByVal Doc As Document)
    NMain.Forget Doc
End Sub

Private Sub App_DocumentBeforeSave(ByVal Doc As Document, SaveAsUI As Boolean, Cancel As Boolean)
    NMain.Saving Doc
End Sub
