Option Explicit

Public Sub FormatPresentationTable()
    On Error GoTo ErrHandler

    Dim rng As Range
    Dim headerRow As Range
    Dim bodyRange As Range
    Dim rowIndex As Long

    Call EnsureBrand

    If Not IsRangeSelected Then
        MsgBox "Please select a table range first.", vbExclamation
        Exit Sub
    End If

    Set rng = Selection

    If Not HasAtLeastRows(rng, 2) Then
        MsgBox "Please select at least a header row and one data row.", vbExclamation
        Exit Sub
    End If

    Set headerRow = rng.Rows(1)
    Set bodyRange = rng.Offset(1, 0).Resize(rng.Rows.Count - 1, rng.Columns.Count)

    Call SafeOff

    With rng
        .Font.Name = Brand.FontName
        .Font.Size = Brand.FontSizeBody
        .Font.Color = Brand.ColorBodyFont
        .VerticalAlignment = xlCenter
        .Borders.LineStyle = xlContinuous
        .Borders.Weight = xlThin
        .Borders.Color = Brand.ColorBorder
        .RowHeight = 18
    End With

    With headerRow
        .Interior.Color = Brand.ColorHeaderFill
        .Font.Color = Brand.ColorHeaderFont
        .Font.Bold = True
        .Font.Size = Brand.FontSizeHeader
        .HorizontalAlignment = xlCenter
    End With

    bodyRange.Interior.Color = RGB(255, 255, 255)

    For rowIndex = 1 To bodyRange.Rows.Count
        If rowIndex Mod 2 = 0 Then
            bodyRange.Rows(rowIndex).Interior.Color = Brand.ColorAltRow
        End If
    Next rowIndex

    rng.Columns.AutoFit

    Call SafeOn

    MsgBox "Presentation table formatted.", vbInformation
    Exit Sub

ErrHandler:
    Call SafeOn
    Call StandardError("FormatPresentationTable")
End Sub

Public Sub FormatNumbersMillions()
    On Error GoTo ErrHandler

    Dim rng As Range

    If Not IsRangeSelected Then
        MsgBox "Please select numeric cells.", vbExclamation
        Exit Sub
    End If

    Set rng = Selection
    rng.NumberFormat = "#,##0.0,;(#,##0.0,)"

    MsgBox "Numbers formatted in millions.", vbInformation
    Exit Sub

ErrHandler:
    Call StandardError("FormatNumbersMillions")
End Sub

Public Sub FormatNumbersPercent()
    On Error GoTo ErrHandler

    Dim rng As Range

    If Not IsRangeSelected Then
        MsgBox "Please select numeric cells.", vbExclamation
        Exit Sub
    End If

    Set rng = Selection
    rng.NumberFormat = "0.0%"

    MsgBox "Percent format applied.", vbInformation
    Exit Sub

ErrHandler:
    Call StandardError("FormatNumbersPercent")
End Sub

Public Sub CreateTitleBand()
    On Error GoTo ErrHandler

    Dim rng As Range

    Call EnsureBrand

    If Not IsRangeSelected Then
        MsgBox "Please select the title cells.", vbExclamation
        Exit Sub
    End If

    Set rng = Selection

    Call SafeOff

    With rng
        .Merge
        .Interior.Color = Brand.ColorTitleFill
        .Font.Name = Brand.FontName
        .Font.Size = Brand.FontSizeTitle
        .Font.Bold = True
        .Font.Color = Brand.ColorTitleFont
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlCenter
        .RowHeight = 24
    End With

    Call SafeOn

    MsgBox "Title band created.", vbInformation
    Exit Sub

ErrHandler:
    Call SafeOn
    Call StandardError("CreateTitleBand")
End Sub

Public Sub ApplyBasicCellStyle()
    On Error GoTo ErrHandler

    Dim rng As Range

    Call EnsureBrand

    If TypeName(Selection) <> "Range" Then
        MsgBox "Please select a range.", vbExclamation
        Exit Sub
    End If

    Set rng = Selection

    With rng
        .Font.Name = Brand.FontName
        .Font.Size = Brand.FontSizeBody
        .Font.Color = Brand.ColorBodyFont
        .VerticalAlignment = xlCenter
    End With

    MsgBox "Basic style applied.", vbInformation
    Exit Sub

ErrHandler:
    Call StandardError("ApplyBasicCellStyle")
End Sub

Public Sub OneClickPolishSelection()
    On Error GoTo ErrHandler

    Call EnsureBrand

    If TypeName(Selection) = "Range" Then
        If Selection.Rows.Count >= 2 And Selection.Columns.Count >= 2 Then
            Call FormatPresentationTable
        Else
            Call ApplyBasicCellStyle
        End If
    Else
        MsgBox "Select a range to polish.", vbExclamation
    End If

    Exit Sub

ErrHandler:
    Call StandardError("OneClickPolishSelection")
End Sub
