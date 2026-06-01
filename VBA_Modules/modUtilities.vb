Option Explicit

Public Function IsRangeSelected() As Boolean
    IsRangeSelected = (TypeName(Selection) = "Range")
End Function

Public Function HasAtLeastRows(ByVal rng As Range, ByVal minRows As Long) As Boolean
    HasAtLeastRows = (rng.Rows.Count >= minRows)
End Function

Public Sub SafeOff()
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.DisplayAlerts = False
End Sub

Public Sub SafeOn()
    Application.ScreenUpdating = True
    Application.EnableEvents = True
    Application.DisplayAlerts = True
End Sub

Public Sub StandardError(ByVal procName As String)
    MsgBox "Error in " & procName & ": " & Err.Description, vbExclamation
End Sub
