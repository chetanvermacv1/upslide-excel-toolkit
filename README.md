# UpSlide Excel Toolkit Add-On

A professional Excel add-in for presentation-ready formatting, styling, and export capabilities.

## Features

### 📊 Formatting
- **Presentation Tables** - Professional table styling with headers, zebra striping, and borders
- **Number Formatting** - Format numbers as millions, percentages, or custom formats
- **Title Bands** - Create branded title headers
- **Basic Cell Styling** - Apply corporate brand styling to cells

### 📈 Charts
- **Corporate Chart Formatting** - Apply brand colors and professional styling
- **Auto-formatting** - Axes, titles, legends, and series colors
- **Grid Lines** - Professional grid line styling

### 🎨 Shapes
- **Alignment Tools** - Align shapes left, middle, or by other anchors
- **Distribution** - Evenly distribute multiple shapes
- **Resize** - Make shapes the same size

### 📄 Export & Display
- **PDF Export** - Export sheets to PDF with automatic naming
- **Clean Workspace** - Remove gridlines and headings for presentations
- **Dashboard Formatting** - One-click formatting for presentation dashboards

### 📸 Utilities
- **Copy as Picture** - Convert ranges to pictures
- **Range Selection** - Smart range validation
- **Error Handling** - Comprehensive error management

## Installation

### For Windows

1. **Download** the latest `.xlam` file from [Releases](https://github.com/chetanvermacv1/upslide-excel-toolkit/releases)
2. **Save** the file to your Excel Add-ins folder:
   - `C:\Users\[YourUsername]\AppData\Roaming\Microsoft\AddIns`
3. **Open Excel** and go to **File → Options → Add-ins**
4. Click **Go...** next to "Excel Add-ins"
5. Check the box next to **UpSlide Excel Toolkit**
6. Click **OK**

### For Mac

1. **Download** the `.xlam` file
2. Save to: `~/Library/Application Support/Microsoft/Office/User Web Add-ins` or use Excel's Add-ins dialog
3. **Open Excel** and go to **Insert → Get Add-ins → My Add-ins**
4. Select and enable the toolkit

## Usage

### Quick Start

#### Format a Table
1. Select your data range (including headers)
2. Run `FormatPresentationTable()`
3. Your table will be formatted with professional styling

#### Format a Chart
1. Click on your chart
2. Run `FormatActiveChartCorporate()`
3. Chart will be styled with brand colors

#### Export to PDF
1. Select the sheet you want to export
2. Run `ExportActiveSheetToPDF()`
3. PDF will be saved in your workbook's folder

#### Align Shapes
1. Select 2+ shapes
2. Run `AlignShapesLeft()`, `AlignShapesMiddle()`, or `DistributeShapesHorizontal()`

### Available Functions

#### Formatting Functions
- `FormatPresentationTable()` - Format selected range as professional table
- `FormatNumbersMillions()` - Format numbers as millions
- `FormatNumbersPercent()` - Format as percentages
- `CreateTitleBand()` - Create branded title bar
- `ApplyBasicCellStyle()` - Apply brand styling to cells
- `OneClickPolishSelection()` - Auto-format selection intelligently

#### Chart Functions
- `FormatActiveChartCorporate()` - Format active chart with brand colors

#### Shape Functions
- `AlignShapesLeft()` - Align left
- `AlignShapesMiddle()` - Align middle
- `DistributeShapesHorizontal()` - Distribute evenly
- `ResizeShapesSame()` - Resize to match first shape

#### Export Functions
- `ExportActiveSheetToPDF()` - Export current sheet to PDF
- `ExportSheetToPicture()` - Copy range as picture
- `CleanActiveSheetView()` - Hide gridlines for presentation

#### Dashboard Functions
- `OneClickFormatDashboard()` - Format dashboard in one click
- `OneClickPolishSelection()` - Polish selected content

## Brand Customization

Edit the brand settings in `modBrand.vb`:

```vb
With Brand
    .FontName = "Calibri"
    .FontSizeBody = 10
    .FontSizeHeader = 11
    .FontSizeTitle = 16
    .ColorPrimary = RGB(31, 78, 121)       ' Navy Blue
    .ColorSecondary = RGB(91, 155, 213)    ' Light Blue
    .ColorHeaderFill = RGB(31, 78, 121)
    .ColorHeaderFont = RGB(255, 255, 255)  ' White
    .ColorBodyFont = RGB(0, 0, 0)          ' Black
    .ColorAltRow = RGB(221, 235, 247)      ' Light Blue
    .ColorBorder = RGB(200, 200, 200)      ' Gray
End With
```

## File Structure

```
upslide-excel-toolkit/
├── README.md                      # This file
├── INSTALLATION.md                # Detailed installation guide
├── QUICK_START.md                 # Quick start guide
├── DEVELOPMENT.md                 # Development guide for contributors
├── CHANGELOG.md                   # Version history
├── LICENSE                        # MIT License
├── .gitignore                     # Git ignore rules
├── VBA_Modules/
│   ├── modBrand.vb               # Brand settings and initialization
│   ├── modUtilities.vb           # Utility and helper functions
│   ├── modFormatting.vb          # Table and cell formatting
│   ├── modCharts.vb              # Chart formatting
│   ├── modShapes.vb              # Shape alignment and distribution
│   ├── modExport.vb              # Export and display utilities
│   └── modLegacy.vb              # Legacy functions (backward compatibility)
└── releases/
    └── UpSlideToolkit.xlam        # Compiled add-in file
```

## Troubleshooting

### Add-in not appearing in Excel
- Verify the `.xlam` file is in the correct folder
- Check **File → Options → Trust Center → Trusted Locations**
- Add the add-ins folder to trusted locations
- Restart Excel

### "Please save the workbook first" error
- Save your Excel file before using export functions
- The toolkit needs a location to save the PDF

### Formatting not applying
- Ensure you have the correct range/chart selected
- Check that macros are enabled in your Excel security settings
- Try running from the **View → Macros** menu

### Shapes not aligning
- Select at least 2 shapes (3 for distribute)
- Ensure shapes are not locked or protected
- Try ungrouping if shapes are grouped

## Contributing

See [DEVELOPMENT.md](DEVELOPMENT.md) for guidelines on contributing to this project.

## License

MIT License - See [LICENSE](LICENSE) for details.

## Support

For issues, feature requests, or questions:
- Open an [Issue](https://github.com/chetanvermacv1/upslide-excel-toolkit/issues)
- Check existing issues for solutions
- Provide details: Excel version, OS, steps to reproduce

## Changelog

See [CHANGELOG.md](CHANGELOG.md) for version history.

## Author

Created by Chetan Verma

---

**Tip:** Enable the Developer tab in Excel (**File → Options → Customize Ribbon**) to access the Macro menu for direct function calls.
