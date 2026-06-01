Option Explicit

Public Sub AlignShapesLeft()
    On Error GoTo ErrHandler

    If Selection.ShapeRange.Count < 2 Then
        MsgBox "Select at least two shapes.", vbExclamation
        Exit Sub
    End If

    Selection.ShapeRange.Align msoAlignLefts, False
    Exit Sub

ErrHandler:
    Call StandardError("AlignShapesLeft")
End Sub

Public Sub AlignShapesMiddle()
    On Error GoTo ErrHandler

    If Selection.ShapeRange.Count < 2 Then
        MsgBox "Select at least two shapes.", vbExclamation
        Exit Sub
    End If

    Selection.ShapeRange.Align msoAlignMiddles, False
    Exit Sub

ErrHandler:
    Call StandardError("AlignShapesMiddle")
End Sub

Public Sub DistributeShapesHorizontal()
    On Error GoTo ErrHandler

    If Selection.ShapeRange.Count < 3 Then
        MsgBox "Select at least three shapes.", vbExclamation
        Exit Sub
    End If

    Selection.ShapeRange.Distribute msoDistributeHorizontally, False
    Exit Sub

ErrHandler:
    Call StandardError("DistributeShapesHorizontal")
End Sub

Public Sub ResizeShapesSame()
    On Error GoTo ErrHandler

    Dim shpRange As ShapeRange
    Dim idx As Long
    Dim baseWidth As Double
    Dim baseHeight As Double

    Set shpRange = Selection.ShapeRange

    If shpRange.Count < 2 Then
        MsgBox "Select at least two shapes.", vbExclamation
        Exit Sub
    End If

    baseWidth = shpRange(1).Width
    baseHeight = shpRange(1).Height

    For idx = 2 To shpRange.Count
        shpRange(idx).Width = baseWidth
        shpRange(idx).Height = baseHeight
    Next idx

    MsgBox "Shapes resized to same dimensions.", vbInformation
    Exit Sub

ErrHandler:
    Call StandardError("ResizeShapesSame")
End Sub
