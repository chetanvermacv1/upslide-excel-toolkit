# Development Guide - UpSlide Excel Toolkit

## For Contributors and Developers

## Project Structure

### VBA Modules

Each module has a specific responsibility:

#### `modBrand.vb` - Brand Configuration
```vb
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
```

**Key Functions:**
- `InitBrand()` - Initialize with default values
- `EnsureBrand()` - Lazy initialization

#### `modUtilities.vb` - Helper Functions

**Range Validation:**
- `IsRangeSelected()` - Check if user selected a range
- `HasAtLeastRows(rng, minRows)` - Validate row count

**Performance:**
- `SafeOff()` - Disable screen updates, events, alerts
- `SafeOn()` - Re-enable all

**Error Handling:**
- `StandardError(procName)` - Show consistent error messages

#### `modFormatting.vb` - Table & Cell Formatting

**Main Functions:**
- `FormatPresentationTable()` - Apply professional table styling
- `FormatNumbersMillions()` - Format as millions
- `FormatNumbersPercent()` - Format as percentages
- `CreateTitleBand()` - Create branded title row
- `ApplyBasicCellStyle()` - Apply body text styling
- `OneClickPolishSelection()` - Smart formatting

#### `modCharts.vb` - Chart Formatting

**Main Functions:**
- `FormatActiveChartCorporate()` - Apply brand colors and styling
  - Sets chart colors based on `Brand.ColorPrimary` and `Brand.ColorSecondary`
  - Formats axes, title, legend
  - Applies grid lines

#### `modShapes.vb` - Shape Tools

**Alignment Functions:**
- `AlignShapesLeft()` - Align multiple shapes
- `AlignShapesMiddle()` - Center alignment
- `DistributeShapesHorizontal()` - Even distribution
- `ResizeShapesSame()` - Match first shape's dimensions

#### `modExport.vb` - Export & Display

**Export Functions:**
- `ExportActiveSheetToPDF()` - Export current sheet
- `ExportSheetToPicture()` - Copy range as picture
- `CleanActiveSheetView()` - Hide UI elements for presentation
- `OneClickFormatDashboard()` - Format dashboard end-to-end

---

## Development Setup

### Create Development Environment

1. **Fork the repository** on GitHub
2. **Clone locally:**
   ```bash
   git clone https://github.com/YOUR_USERNAME/upslide-excel-toolkit.git
   ```

3. **Create a test workbook** (`.xlsm`):
   - Open Excel
   - Create new workbook
   - Save as "UpSlideToolkit_Dev.xlsm"

4. **Import VBA modules:**
   - Press `Alt + F11`
   - **File → Import File...**
   - Import each `.vb` file from `VBA_Modules/` folder

5. **Create test data:**
   - Sample table (5+ rows, 3+ columns)
   - Sample chart
   - Sample shapes

---

## Coding Standards

### Naming Conventions

**Variables:**
- `rng` - Range object
- `ws` - Worksheet object
- `wb` - Workbook object
- `cht` - Chart object
- `shp` - Shape object
- `s` - Series object

**Procedures:**
- Functions: `PascalCase` (e.g., `FormatPresentationTable`)
- Procedures: `PascalCase` (e.g., `ApplyBasicCellStyle`)
- Private: Prefix with underscore (e.g., `_ValidateSelection`)

**Constants:**
- `CONSTANT_NAME` (all caps with underscores)

### Error Handling Pattern

All public procedures should follow this pattern:

```vb
Public Sub MyFunction()
    On Error GoTo ErrHandler
    
    ' Validation
    If TypeName(Selection) <> "Range" Then
        MsgBox "Please select a range.", vbExclamation
        Exit Sub
    End If
    
    ' Performance optimization
    Call SafeOff
    
    ' Main logic
    ' ...
    
    Call SafeOn
    MsgBox "Operation completed.", vbInformation
    Exit Sub

ErrHandler:
    Call SafeOn
    Call StandardError("MyFunction")
End Sub
```

### Documentation

Add comments for complex logic:

```vb
' Apply zebra striping to alternating rows
For rowIndex = 1 To bodyRange.Rows.Count
    If rowIndex Mod 2 = 0 Then
        bodyRange.Rows(rowIndex).Interior.Color = Brand.ColorAltRow
    End If
Next rowIndex
```

---

## Adding New Features

### Example: Add a New Formatting Function

**Step 1:** Define the function in appropriate module

```vb
Public Sub ApplyStrikethrough()
    On Error GoTo ErrHandler
    
    If Not IsRangeSelected Then
        MsgBox "Please select a range.", vbExclamation
        Exit Sub
    End If
    
    Selection.Font.Strikethrough = True
    MsgBox "Strikethrough applied.", vbInformation
    Exit Sub

ErrHandler:
    Call StandardError("ApplyStrikethrough")
End Sub
```

**Step 2:** Update README.md with new function

**Step 3:** Test thoroughly with various inputs

**Step 4:** Commit and push:
```bash
git add -A
git commit -m "feat: Add strikethrough formatting function"
git push origin feature-branch-name
```

**Step 5:** Create Pull Request on GitHub

---

## Testing Procedures

### Unit Testing Checklist

Before committing changes:

- [ ] Function works with valid input
- [ ] Function handles empty/null selection gracefully
- [ ] Error messages are clear
- [ ] No Excel crashes or hangs
- [ ] Performance is acceptable (< 2 sec for normal operations)
- [ ] Undo functionality works
- [ ] Works with different Excel versions (2016, 2019, 365)

### Integration Testing

- [ ] All modules load without conflicts
- [ ] Brand settings apply correctly across all functions
- [ ] SafeOff/SafeOn doesn't break UI
- [ ] Error handling doesn't suppress important errors

---

## Building the Add-in

### Creating `.xlam` File

1. **In your development workbook:**
   - Verify all modules are present and functional
   - Test all public functions

2. **Save as Add-in:**
   - **File → Save As**
   - **File name:** UpSlideToolkit
   - **File type:** Excel Add-in (`.xlam`)
   - **Location:** Desktop (for now)

3. **Test the add-in:**
   - Close the workbook
   - Close Excel
   - Move `.xlam` to AddIns folder
   - Open Excel and enable the add-in
   - Create new workbook and test functions

4. **Package for release:**
   - Move `.xlam` to `releases/` folder
   - Create release on GitHub with `.xlam` file

---

## Git Workflow

### Branch Naming

- `main` - Production code
- `develop` - Development branch
- `feature/description` - New features
- `bugfix/description` - Bug fixes
- `docs/description` - Documentation updates

### Commit Messages

Follow Conventional Commits:

```
feat: Add new formatting function
fix: Correct error handling in chart formatting
docs: Update installation guide
refactor: Simplify table formatting logic
test: Add test cases for brand initialization
```

### Pull Request Process

1. Create feature branch from `develop`
2. Make changes and commit
3. Push branch and create Pull Request
4. Request review
5. Address feedback
6. Merge to `develop` after approval
7. Merge `develop` to `main` for release

---

## Performance Optimization

### Best Practices

1. **Disable screen updates during bulk operations:**
   ```vb
   Call SafeOff
   ' Bulk operations here
   Call SafeOn
   ```

2. **Use `With` statements:**
   ```vb
   ' Good - single object reference
   With rng
       .Font.Bold = True
       .Font.Color = RGB(0, 0, 0)
   End With
   ```

3. **Avoid loops where possible:**
   ```vb
   ' Instead of looping through cells, apply to entire range
   Selection.Font.Bold = True
   ```

4. **Cache object references:**
   ```vb
   Dim rng As Range
   Set rng = Selection  ' Cache instead of using Selection multiple times
   ```

---

## Debugging Tips

### Common Issues

**Issue:** "Object required" error
- **Cause:** Object not properly set before use
- **Fix:** Add `Set` statement; check selection validity

**Issue:** Formatting not applying
- **Cause:** Wrong object type or locked range
- **Fix:** Validate object type; check sheet/range protection

**Issue:** Add-in not loading
- **Cause:** Syntax error or missing reference
- **Fix:** Check VBA editor for errors; verify all imports completed

### Debug Mode

1. Press `Alt + F11` to open VBA Editor
2. Set breakpoints by clicking line numbers
3. Press `F5` to run, hits breakpoint
4. Use **Debug → Locals Window** to inspect variables
5. Press `F8` to step through code line-by-line

---

## Documentation

### Update These Files When Making Changes

- **README.md** - New features or usage changes
- **INSTALLATION.md** - Installation changes
- **DEVELOPMENT.md** - Development process updates (this file)
- **CHANGELOG.md** - Version history

### Document Function Purpose

Add comments to new functions:

```vb
' Purpose: Format range as professional presentation table
' Parameters: None (uses Selection)
' Returns: None
' Pre-conditions: User must select range with at least 2 rows
' Side-effects: Modifies formatting of selected range
Public Sub FormatPresentationTable()
    ' ...
End Sub
```

---

## Releasing Updates

### Release Checklist

- [ ] All tests pass
- [ ] README.md updated
- [ ] CHANGELOG.md updated with new version
- [ ] Version number updated
- [ ] `.xlam` file built and tested
- [ ] Create GitHub Release with:
  - Version tag (e.g., `v1.0.1`)
  - Release notes
  - `.xlam` file attached

### Version Numbering

Use Semantic Versioning: `MAJOR.MINOR.PATCH`

- **MAJOR** - Breaking changes
- **MINOR** - New features (backward compatible)
- **PATCH** - Bug fixes

---

## Resources

- [VBA Language Reference](https://docs.microsoft.com/en-us/office/vba/language/reference)
- [Excel Object Model](https://docs.microsoft.com/en-us/office/vba/api/overview/excel)
- [Creating Excel Add-ins](https://docs.microsoft.com/en-us/office/dev/add-ins/excel/excel-add-ins-overview)
- [RGB Color Reference](https://www.rapidtables.com/web/color/RGB_Color.html)

---

## Questions or Suggestions?

Open an issue on GitHub or contact the maintainer.
