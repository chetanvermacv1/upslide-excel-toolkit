Option Explicit

' ==========================================
' Brand Settings
' UpSlide-like styling configuration
' ==========================================

Public Type TBrandStyle
    FontName As String
    FontSizeBody As Double
    FontSizeHeader As Double
    FontSizeTitle As Double
    ColorPrimary As Long
    ColorSecondary As Long
    ColorHeaderFill As Long
    ColorHeaderFont As Long
    ColorBodyFont As Long
    ColorAltRow As Long
    ColorBorder As Long
    ColorTitleFill As Long
    ColorTitleFont As Long
End Type

Public Brand As TBrandStyle

Public Sub InitBrand()
    With Brand
        .FontName = "Calibri"
        .FontSizeBody = 10
        .FontSizeHeader = 11
        .FontSizeTitle = 16

        .ColorPrimary = RGB(31, 78, 121)
        .ColorSecondary = RGB(91, 155, 213)
        .ColorHeaderFill = RGB(31, 78, 121)
        .ColorHeaderFont = RGB(255, 255, 255)
        .ColorBodyFont = RGB(0, 0, 0)
        .ColorAltRow = RGB(221, 235, 247)
        .ColorBorder = RGB(200, 200, 200)
        .ColorTitleFill = RGB(47, 84, 150)
        .ColorTitleFont = RGB(255, 255, 255)
    End With
End Sub

Public Sub EnsureBrand()
    If Brand.FontName = "" Then
        InitBrand
    End If
End Sub
