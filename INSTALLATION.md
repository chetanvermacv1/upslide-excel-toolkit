# Installation Guide - UpSlide Excel Toolkit

## System Requirements

- **Excel 2016 or later** (Windows or Mac)
- **VBA Support Enabled** (Macro-Enabled Workbooks)
- **Administrator Access** (for first-time setup)

## Windows Installation (Step-by-Step)

### Step 1: Locate Your Add-ins Folder

**Standard Path:**
```
C:\Users\[YourUsername]\AppData\Roaming\Microsoft\AddIns
```

**To access this folder:**
1. Press `Win + R`
2. Type: `%AppData%\Microsoft\AddIns`
3. Press Enter

### Step 2: Download the Add-in

1. Go to [Releases](https://github.com/chetanvermacv1/upslide-excel-toolkit/releases)
2. Download `UpSlideToolkit.xlam` (latest version)
3. Save it to the AddIns folder from Step 1

### Step 3: Enable in Excel

1. **Close all Excel windows**
2. **Open Excel**
3. Go to **File → Options** (bottom left)
4. Select **Add-ins** (left panel)
5. At the bottom, find "Manage:" dropdown, select **"Excel Add-ins"**
6. Click **Go...**
7. Check the box next to **"UpSlide Excel Toolkit"**
8. Click **OK**

### Step 4: Verify Installation

1. Look for the toolkit menu in the **Developer** tab
2. Or press `Alt + F11` to open VBA editor
3. In the Project Explorer, you should see the add-in listed

---

## Mac Installation (Step-by-Step)

### Step 1: Locate Your Add-ins Folder

**Path for Office 365:**
```
~/Library/Group Containers/UBF8T346G9.Office/User Web Add-ins
```

**To access (Finder):**
1. Press `Cmd + Shift + G`
2. Paste the path above
3. Click Go

### Step 2: Download the Add-in

1. Go to [Releases](https://github.com/chetanvermacv1/upslide-excel-toolkit/releases)
2. Download `UpSlideToolkit.xlam`
3. Save to the folder from Step 1

### Step 3: Enable in Excel

1. **Close all Excel windows**
2. **Open Excel**
3. Go to **Excel → Preferences** (top menu)
4. Select **Security → Trusted Locations**
5. Add your add-ins folder to trusted locations
6. Go to **Insert → Get Add-ins → My Add-ins**
7. Find and enable **UpSlide Excel Toolkit**

### Step 4: Verify Installation

1. Create a new workbook
2. Go to **Insert → Add-ins** to see your installed add-in
3. You should see the toolkit listed

---

## Alternative: Manual Installation (All Platforms)

### Method: Import VBA Modules Directly

If you prefer to avoid the add-in folder:

1. **Open or create** an Excel workbook (`.xlsm`)
2. Press `Alt + F11` to open VBA Editor
3. Go to **File → Import File...**
4. Download modules from the `VBA_Modules/` folder in the repo
5. Import each `.vb` file:
   - `modBrand.vb`
   - `modUtilities.vb`
   - `modFormatting.vb`
   - `modCharts.vb`
   - `modShapes.vb`
   - `modExport.vb`
   - `modLegacy.vb` (optional)
6. **Save as Macro-Enabled Workbook** (`.xlsm`)

---

## Trust Center Settings

If you get security warnings:

### Windows
1. **File → Options → Trust Center**
2. Click **Trust Center Settings...**
3. Go to **Trusted Locations**
4. Click **Add New Location...**
5. Browse to: `C:\Users\[YourUsername]\AppData\Roaming\Microsoft\AddIns`
6. Check "Subfolders of this location are also trusted"
7. Click **OK**

### Mac
1. **Excel → Preferences → Security**
2. Click **Trusted Locations...**
3. Add your add-ins folder
4. Restart Excel

---

## Troubleshooting Installation

### Problem: Add-in not showing in Excel

**Solution:**
- Verify file is in correct folder (see paths above)
- Check filename is exactly: `UpSlideToolkit.xlam`
- Restart Excel completely
- Check Trust Center settings (see above)
- Try saving file as `.xlam` (Macro-Enabled Add-in) format

### Problem: "Cannot find add-in" error

**Solution:**
- Make sure the folder path has no special characters
- Move the file to a folder without spaces if possible
- Verify read/write permissions on the folder
- Try moving to Desktop and installing from there

### Problem: Macros disabled warning

**Solution:**
- Go to **File → Options → Trust Center → Trust Center Settings...**
- Select **Macro Settings**
- Choose: **Disable all macros with notification**
- Or: **Enable all macros** (for trusted sources)
- Click OK and restart Excel

### Problem: Add-in loads but functions not available

**Solution:**
- Open VBA Editor: `Alt + F11`
- In Project Explorer, verify all modules are present
- Check for red error indicators
- Unload and reload the add-in:
  - **File → Options → Add-ins**
  - Select the toolkit, click **Go...**
  - Uncheck, click OK
  - Repeat and check to re-enable

### Problem: "Cannot load add-in" on startup

**Solution:**
- Move `.xlam` file out of AddIns folder
- Restart Excel
- Close Excel completely
- Move file back
- Restart Excel
- Enable in Add-ins dialog again

---

## Uninstallation

### To Remove the Add-in

1. **File → Options → Add-ins**
2. Select **Excel Add-ins** in "Manage:" dropdown
3. Click **Go...**
4. Uncheck **UpSlide Excel Toolkit**
5. Click **OK**
6. Navigate to your AddIns folder (see paths above)
7. Delete `UpSlideToolkit.xlam`
8. Restart Excel

---

## Getting Help

If you encounter issues:

1. Check this guide again
2. Review the [README.md](README.md) Troubleshooting section
3. Review the [QUICK_START.md](QUICK_START.md)
4. Open an issue on GitHub: https://github.com/chetanvermacv1/upslide-excel-toolkit/issues
5. Include:
   - Your OS and Excel version
   - Steps you followed
   - Any error messages

---

## Next Steps

After successful installation:

1. Open **README.md** for feature overview
2. Read **QUICK_START.md** for quick usage
3. Customize brand settings in `modBrand.vb` if desired
4. Start using the toolkit in your presentations!
