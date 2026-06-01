Option Explicit

Public Sub ExportActiveSheetToPDF()
    On Error GoTo ErrHandler

    Dim pdfPath As String
    Dim fileName As String

    If ThisWorkbook.Path = "" Then
        MsgBox "Please save the workbook first.", vbExclamation
        Exit Sub
    End If

    fileName = ActiveSheet.Name & "_" & Format(Now, "yyyymmdd_hhnnss") & ".pdf"
    pdfPath = ThisWorkbook.Path & "\" & fileName

    ActiveSheet.ExportAsFixedFormat Type:=xlTypePDF, _
                                    Filename:=pdfPath, _
                                    Quality:=xlQualityStandard, _
                                    IncludeDocProperties:=True, _
                                    IgnorePrintAreas:=False, _
                                    OpenAfterPublish:=True

    MsgBox "PDF exported to:" & vbCrLf & pdfPath, vbInformation
    Exit Sub

ErrHandler:
    Call StandardError("ExportActiveSheetToPDF")
End Sub

Public Sub ExportSheetToPicture()
    On Error GoTo ErrHandler

    If TypeName(Selection) <> "Range" Then
        MsgBox "Please select a range first.", vbExclamation
        Exit Sub
    End If

    Selection.CopyPicture Appearance:=xlScreen, Format:=xlPicture
    MsgBox "Range copied as picture.", vbInformation
    Exit Sub

ErrHandler:
    Call StandardError("ExportSheetToPicture")
End Sub

Public Sub CleanActiveSheetView()
    On Error GoTo ErrHandler

    ActiveWindow.DisplayGridlines = False
    ActiveWindow.DisplayHeadings = False
    ActiveWindow.Zoom = 85

    MsgBox "Active sheet cleaned for presentation.", vbInformation
    Exit Sub

ErrHandler:
    Call StandardError("CleanActiveSheetView")
End Sub

Public Sub OneClickFormatDashboard()
    On Error GoTo ErrHandler

    Call CleanActiveSheetView

    If TypeName(Selection) = "Range" Then
        Call FormatPresentationTable
    End If

    MsgBox "Dashboard formatting complete.", vbInformation
    Exit Sub

ErrHandler:
    Call StandardError("OneClickFormatDashboard")
End Sub
