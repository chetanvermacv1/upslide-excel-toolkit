Option Explicit

Public Sub FormatActiveChartCorporate()
    On Error GoTo ErrHandler

    Dim seriesItem As Series

    Call EnsureBrand

    If ActiveChart Is Nothing Then
        MsgBox "Please select a chart first.", vbExclamation
        Exit Sub
    End If

    Call SafeOff

    With ActiveChart
        .ChartArea.Format.Fill.ForeColor.RGB = RGB(255, 255, 255)
        .ChartArea.Format.Line.Visible = msoFalse

        .HasTitle = True
        With .ChartTitle.Format.TextFrame2.TextRange.Font
            .Name = Brand.FontName
            .Size = 14
            .Bold = msoTrue
            .Fill.ForeColor.RGB = Brand.ColorPrimary
        End With

        On Error Resume Next
        .Axes(xlCategory).TickLabels.Font.Name = Brand.FontName
        .Axes(xlCategory).TickLabels.Font.Size = 10
        .Axes(xlValue).TickLabels.Font.Name = Brand.FontName
        .Axes(xlValue).TickLabels.Font.Size = 10
        .Axes(xlValue).HasMajorGridlines = True
        .Axes(xlValue).MajorGridlines.Format.Line.ForeColor.RGB = RGB(220, 220, 220)
        On Error GoTo ErrHandler

        .Legend.Font.Name = Brand.FontName
        .Legend.Font.Size = 9
    End With

    For Each seriesItem In ActiveChart.SeriesCollection
        seriesItem.Format.Line.Weight = 1.5
    Next seriesItem

    If ActiveChart.SeriesCollection.Count >= 1 Then
        ActiveChart.SeriesCollection(1).Format.Fill.ForeColor.RGB = Brand.ColorPrimary
        ActiveChart.SeriesCollection(1).Format.Line.ForeColor.RGB = Brand.ColorPrimary
    End If

    If ActiveChart.SeriesCollection.Count >= 2 Then
        ActiveChart.SeriesCollection(2).Format.Fill.ForeColor.RGB = Brand.ColorSecondary
        ActiveChart.SeriesCollection(2).Format.Line.ForeColor.RGB = Brand.ColorSecondary
    End If

    Call SafeOn

    MsgBox "Chart formatted.", vbInformation
    Exit Sub

ErrHandler:
    Call SafeOn
    Call StandardError("FormatActiveChartCorporate")
End Sub
