Option Explicit

' ============================
' Legacy Functions (Reference)
' These functions are included for compatibility
' New code should use the organized modules above
' ============================

' Deprecated: Use FormatPresentationTable() instead
Public Sub FormatSelectedChart()
    Dim s As Series

    If ActiveChart Is Nothing Then
        MsgBox "Please select a chart first.", vbExclamation
        Exit Sub
    End If

    With ActiveChart
        .ChartArea.Format.Fill.ForeColor.RGB = RGB(255, 255, 255)
        .ChartArea.Format.Line.Visible = msoFalse

        .HasTitle = True
        .ChartTitle.Font.Name = "Calibri"
        .ChartTitle.Font.Size = 14
        .ChartTitle.Font.Bold = True

        On Error Resume Next
        .Axes(xlCategory).TickLabels.Font.Name = "Calibri"
        .Axes(xlCategory).TickLabels.Font.Size = 10
        .Axes(xlValue).TickLabels.Font.Name = "Calibri"
        .Axes(xlValue).TickLabels.Font.Size = 10
        On Error GoTo 0

        .Legend.Font.Name = "Calibri"
        .Legend.Font.Size = 9
    End With

    For Each s In ActiveChart.SeriesCollection
        s.Format.Line.Weight = 1.5
    Next s

    MsgBox "Chart formatted in presentation style.", vbInformation
End Sub

' Deprecated: Use AlignShapesLeft() instead
Public Sub AlignSelectedShapesLeft()
    If Selection.ShapeRange.Count < 2 Then
        MsgBox "Select at least two shapes.", vbExclamation
        Exit Sub
    End If

    Selection.ShapeRange.Align msoAlignLefts, False
End Sub

' Deprecated: Use AlignShapesMiddle() instead
Public Sub AlignSelectedShapesMiddle()
    If Selection.ShapeRange.Count < 2 Then
        MsgBox "Select at least two shapes.", vbExclamation
        Exit Sub
    End If

    Selection.ShapeRange.Align msoAlignMiddles, False
End Sub

' Deprecated: Use DistributeShapesHorizontal() instead
Public Sub DistributeSelectedShapesHorizontally()
    If Selection.ShapeRange.Count < 3 Then
        MsgBox "Select at least three shapes.", vbExclamation
        Exit Sub
    End If

    Selection.ShapeRange.Distribute msoDistributeHorizontally, False
End Sub

' Deprecated: Use ResizeShapesSame() instead
Public Sub MakeSelectedShapesSameSize()
    Dim shpRange As ShapeRange
    Dim baseWidth As Double
    Dim baseHeight As Double
    Dim i As Long

    Set shpRange = Selection.ShapeRange

    If shpRange.Count < 2 Then
        MsgBox "Select at least two shapes.", vbExclamation
        Exit Sub
    End If

    baseWidth = shpRange(1).Width
    baseHeight = shpRange(1).Height

    For i = 2 To shpRange.Count
        shpRange(i).Width = baseWidth
        shpRange(i).Height = baseHeight
    Next i

    MsgBox "Selected shapes resized to match the first shape.", vbInformation
End Sub
