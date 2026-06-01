# Quick Start Guide - UpSlide Excel Toolkit

## Installation (60 seconds)

1. Download `UpSlideToolkit.xlam` from [Releases](https://github.com/chetanvermacv1/upslide-excel-toolkit/releases)
2. Save to: `C:\Users\[You]\AppData\Roaming\Microsoft\AddIns`
3. Open Excel → **File → Options → Add-ins** → **Go...**
4. Check **UpSlide Excel Toolkit** → **OK**
5. ✅ Done!

*For detailed instructions, see [INSTALLATION.md](INSTALLATION.md)*

---

## Top 5 Features

### 1. 📊 Format a Professional Table

```
1. Select your data (including headers)
2. Press Alt + F11 → View → Macros
3. Run: FormatPresentationTable()
```

**Result:** Professional styling with headers, borders, zebra striping

### 2. 📈 Style Your Chart

```
1. Click your chart
2. Alt + F11 → View → Macros
3. Run: FormatActiveChartCorporate()
```

**Result:** Brand colors, proper fonts, clean look

### 3. 📄 Export to PDF

```
1. Select the sheet you want to export
2. Alt + F11 → View → Macros
3. Run: ExportActiveSheetToPDF()
```

**Result:** PDF saved automatically with timestamp

### 4. 🎨 Align Shapes

```
1. Select 2+ shapes
2. Alt + F11 → View → Macros
3. Run: AlignShapesLeft() or AlignShapesMiddle()
```

**Result:** Perfectly aligned shapes

### 5. 📋 One-Click Dashboard

```
1. Select your dashboard content
2. Alt + F11 → View → Macros
3. Run: OneClickFormatDashboard()
```

**Result:** Clean, professional dashboard

---

## Accessing Functions

### Method 1: Macros Menu (Easiest)

1. **Alt + F11** → Opens VBA Editor
2. **View → Macros** → Lists all functions
3. **Select and Run**

### Method 2: Developer Tab

1. **File → Options → Customize Ribbon**
2. Check **Developer**
3. Click **Developer → Macros**
4. Select and Run

### Method 3: Direct VBA (Advanced)

1. **Alt + F11** → Opens VBA Editor
2. Click function in Project Explorer
3. **F5** to run

---

## Available Functions

### Formatting
- `FormatPresentationTable()` - Professional table
- `FormatNumbersMillions()` - Numbers as millions
- `FormatNumbersPercent()` - Percentages
- `CreateTitleBand()` - Title header
- `ApplyBasicCellStyle()` - Cell styling
- `OneClickPolishSelection()` - Smart format

### Charts
- `FormatActiveChartCorporate()` - Professional chart

### Shapes
- `AlignShapesLeft()` - Align left
- `AlignShapesMiddle()` - Align middle
- `DistributeShapesHorizontal()` - Distribute evenly
- `ResizeShapesSame()` - Same size

### Export
- `ExportActiveSheetToPDF()` - Export to PDF
- `ExportSheetToPicture()` - Copy as picture
- `CleanActiveSheetView()` - Hide UI elements

### Dashboard
- `OneClickFormatDashboard()` - Format all at once

---

## Common Scenarios

### Scenario 1: Format Sales Report Table

```
1. Prepare table with headers and data
2. Select the entire range
3. Run: FormatPresentationTable()
4. Done! Professional table with colors and borders
```

### Scenario 2: Create Presentation Dashboard

```
1. Create title in first row
2. Select title → Run: CreateTitleBand()
3. Select data table → Run: FormatPresentationTable()
4. Select chart → Run: FormatActiveChartCorporate()
5. Run: CleanActiveSheetView()
6. Export: ExportActiveSheetToPDF()
```

### Scenario 3: Align Multiple Logos

```
1. Select all logo shapes
2. Run: AlignShapesMiddle() to center align
3. Run: DistributeShapesHorizontal() to space evenly
```

### Scenario 4: Format Numbers

```
1. Select number cells
2. Run: FormatNumbersMillions() for millions
   OR FormatNumbersPercent() for percentages
```

---

## Customizing Brand Colors

### Edit Brand Settings

1. **Alt + F11** → Opens VBA Editor
2. **Project Explorer → modBrand**
3. Find `InitBrand()` function
4. Edit RGB values:

```vb
.ColorPrimary = RGB(31, 78, 121)        ' Change this
.ColorSecondary = RGB(91, 155, 213)     ' And this
```

### Common Colors

```vb
Navy Blue:      RGB(31, 78, 121)
Sky Blue:       RGB(91, 155, 213)
Light Gray:     RGB(221, 235, 247)
Dark Gray:      RGB(200, 200, 200)
Red:            RGB(255, 0, 0)
Green:          RGB(0, 176, 80)
Gold:           RGB(255, 192, 0)
```

---

## Troubleshooting

### "Please select a range" error
→ Make sure you've selected cells before running the macro

### "Please select a chart" error
→ Click on the chart itself, not just near it

### "Select at least two shapes" error
→ Hold Shift and click multiple shapes to select them all

### Add-in not showing
→ See [INSTALLATION.md](INSTALLATION.md) Troubleshooting section

### Macros disabled warning
→ **File → Options → Trust Center → Enable macros**

---

## Next Steps

✅ Installation complete!

1. **Try the 5 features above**
2. **Customize brand colors** to match your company
3. **Create templates** for common formats
4. **Share with your team**

---

## Questions?

- See [README.md](README.md) for full documentation
- See [INSTALLATION.md](INSTALLATION.md) for detailed setup
- Open issue on [GitHub](https://github.com/chetanvermacv1/upslide-excel-toolkit/issues)

---

**Happy formatting! 🎉**
