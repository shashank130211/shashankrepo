# SETUP GUIDE - Complete Step-by-Step

## Overview

This guide walks you through setting up the PowerPoint automation system step-by-step. Expected time: **5-10 minutes**.

---

## Prerequisites

✓ Python 3.8+ installed
✓ Excel file (App_ppt_macro_config.xlsm)
✓ PowerPoint template (App_Final_Sample_Deck 6.pptx)
✓ Windows/Mac/Linux system

---

## STEP 1: Install Python Dependencies

### On Windows (PowerShell):

```powershell
cd C:\Users\YourName\Desktop\ppt_auto
pip install -r requirements.txt
```

### On Mac/Linux:

```bash
cd ~/Desktop/ppt_auto
pip3 install -r requirements.txt
```

**Expected output:**
```
Successfully installed python-pptx-0.6.21 pandas-2.0.3 openpyxl-3.1.2
```

If you get an error, try:
```bash
python -m pip install --upgrade pip
pip install -r requirements.txt
```

---

## STEP 2: Copy Files to Correct Locations

Your project structure should look like:

```
ppt_auto/
├── data/
│   └── App_ppt_macro_config.xlsm          <- COPY HERE
├── templates/
│   └── App_Final_Sample_Deck 6.pptx       <- COPY HERE
├── output/
│   └── (empty - will be created)
├── mappings/
│   └── ppt_mapping.json
├── services/
├── main.py
└── requirements.txt
```

If files are in the root folder, move them:

### Windows (PowerShell):

```powershell
# Copy Excel to data folder
Copy-Item "App_ppt_macro_config.xlsm" -Destination "data/"

# Copy template to templates folder
Copy-Item "App_Final_Sample_Deck 6.pptx" -Destination "templates/"
```

### Mac/Linux:

```bash
cp App_ppt_macro_config.xlsm data/
cp "App_Final_Sample_Deck 6.pptx" templates/
```

---

## STEP 3: Inspect Your Template

Before configuring mapping, understand your template's structure:

```bash
python inspect_template.py
```

**This will show:**
```
================================================================================
TEMPLATE INSPECTOR: App_Final_Sample_Deck 6.pptx
================================================================================

Total slides: 3

────────────────────────────────────────────────────────────────────────────────
SLIDE 0 (0-based index: 0)
────────────────────────────────────────────────────────────────────────────────

  Total text shapes: 2

  [0] Title 1
      ├─ Has placeholder: True
      ├─ Current text: "Click to edit Master title style"
      └─ Size: 9144000 x 1371600

  [1] Subtitle 2
      ├─ Has placeholder: True
      ├─ Current text: "Click to edit Master subtitle style"
      └─ Size: 9144000 x 2896050
```

**Write down the indices for each slide:**
- Slide 0: Placeholder 0 = Title, Placeholder 1 = Subtitle
- Slide 1: Placeholder 0 = Content, etc.

---

## STEP 4: Configure Mapping

Edit `mappings/ppt_mapping.json` based on your template inspection.

### Example: If Template Has 3 Slides

**Slide 0:** Title + Subtitle
**Slide 1:** Content Title + Body
**Slide 2:** Summary Title + Summary Text

### Simple Mapping Configuration

```json
{
  "metadata": {
    "description": "My PPT Automation",
    "template_file": "templates/App_Final_Sample_Deck 6.pptx",
    "excel_file": "data/App_ppt_macro_config.xlsm",
    "output_file": "output/generated_ppt.pptx",
    "last_updated": "2026-02-09"
  },
  "mappings": [
    {
      "id": "title_slide",
      "slide_index": 0,
      "elements": [
        {
          "type": "text",
          "placeholder_index": 0,
          "excel_sheet": "Sheet1",
          "excel_cell": "A1",
          "description": "Presentation Title"
        },
        {
          "type": "text",
          "placeholder_index": 1,
          "excel_sheet": "Sheet1",
          "excel_cell": "A2",
          "description": "Presentation Subtitle"
        }
      ]
    },
    {
      "id": "content_slide",
      "slide_index": 1,
      "elements": [
        {
          "type": "text",
          "placeholder_index": 0,
          "excel_sheet": "Sheet1",
          "excel_cell": "A3",
          "description": "Content Slide Title"
        },
        {
          "type": "text",
          "placeholder_index": 1,
          "excel_sheet": "Sheet1",
          "excel_cell": "A4",
          "description": "Content Slide Body"
        }
      ]
    }
  ]
}
```

### Key Points

- **slide_index**: Start at 0
  - 0 = First slide
  - 1 = Second slide
  - 2 = Third slide

- **placeholder_index**: Start at 0
  - 0 = First text box on that slide
  - 1 = Second text box on that slide
  - Use `inspect_template.py` output to determine

- **excel_sheet**: Name of Excel worksheet
  - Usually "Sheet1"
  - Can be any sheet name

- **excel_cell**: Excel cell reference
  - A1, B2, C3, etc.
  - Must contain the data you want

---

## STEP 5: Prepare Excel Data

Your Excel file should have data in the cells you referenced in mapping.

**Example:**

| Cell | Value |
|------|-------|
| A1 | "Annual Report 2026" |
| A2 | "Finance Department" |
| A3 | "Q1 Results" |
| A4 | "Revenue increased 15% YoY" |

The system will read these values and insert them into the PPT.

**Important:**
- Keep Excel file simple
- Use consistent data types
- No complex formulas needed
- Empty cells become empty text

---

## STEP 6: Test the System

### First Run:

```bash
python main.py
```

**Expected output:**
```
================================================================================
POWERPOINT AUTOMATION ENGINE INITIALIZED
================================================================================
2026-02-09 10:30:45 - root - INFO - ✓ Excel file found
2026-02-09 10:30:45 - root - INFO - ✓ Template file found
================================================================================
STEP 1: READING EXCEL DATA
================================================================================
2026-02-09 10:30:45 - root - INFO - ✓ Excel data extracted successfully

================================================================================
STEP 2: GENERATING PRESENTATION
================================================================================
2026-02-09 10:30:45 - root - INFO - ✓ Presentation generated successfully

================================================================================
✓ AUTOMATION COMPLETED SUCCESSFULLY
================================================================================
📄 Download your PPT: C:\Users\YourName\Desktop\ppt_auto\output\generated_ppt.pptx
```

### Verify Output

1. Check `output/generated_ppt.pptx` exists
2. Open it in PowerPoint
3. Verify data from Excel appears in slides
4. Verify template formatting is unchanged

**If something's wrong:**
- Check placeholder indices (run `inspect_template.py` again)
- Verify Excel cells contain data
- Check mapping JSON syntax (use a JSON validator)

---

## STEP 7: Verify Template Not Modified

Your original template should never change:

### Windows:

```powershell
# Get original file size
(Get-Item "templates/App_Final_Sample_Deck 6.pptx").Length

# Run automation
python main.py

# Get file size again (should be exactly same)
(Get-Item "templates/App_Final_Sample_Deck 6.pptx").Length
```

### Mac/Linux:

```bash
# Get original file size
ls -lh templates/"App_Final_Sample_Deck 6.pptx"

# Run automation
python main.py

# Get file size again (should be exactly same)
ls -lh templates/"App_Final_Sample_Deck 6.pptx"
```

If file size is the same ✓, template is safe.

---

## STEP 8: Test with Updated Excel Data

Now test that changes in Excel automatically generate new PPTs:

1. **Update Excel file:**
   - Open `data/App_ppt_macro_config.xlsm`
   - Change value in cell A1 to something different
   - Save the file

2. **Generate new PPT:**
   ```bash
   python main.py
   ```

3. **Check output:**
   - Open new `output/generated_ppt.pptx`
   - Verify new data appears

**Success if:**
- New PPT has updated data
- Template formatting unchanged
- No errors in console

---

## STEP 9: Optional - Set Up Web Server

For automated/scheduled generation, use the optional Flask server:

```bash
pip install flask
python app_server.py
```

Then visit:
```
http://localhost:5000/generate
```

---

## STEP 10: Production Deployment

### Schedule Regular Updates (Windows Task Scheduler):

```powershell
# Create scheduled task
$action = New-ScheduledTaskAction -Execute "python" -Argument "main.py"
$trigger = New-ScheduledTaskTrigger -Daily -At 9:00AM
Register-ScheduledTask -Action $action -Trigger $trigger -TaskName "PPT_Auto_Generation"
```

### Schedule Regular Updates (Mac/Linux Cron):

```bash
# Edit crontab
crontab -e

# Add this line (run daily at 9:00 AM):
0 9 * * * cd /path/to/ppt_auto && python main.py
```

---

## Troubleshooting

### Issue: "ModuleNotFoundError: No module named 'pptx'"

**Solution:**
```bash
pip install -r requirements.txt
```

### Issue: "FileNotFoundError: Excel file not found"

**Solution:**
- Move `App_ppt_macro_config.xlsm` to `data/` folder
- Verify path in `ppt_mapping.json` is correct

### Issue: "Placeholder index out of range"

**Solution:**
1. Run `inspect_template.py`
2. Count text boxes again
3. Update `placeholder_index` in mapping
4. Rerun `main.py`

### Issue: "Excel file is locked"

**Solution:**
- Close Excel file
- Windows: Restart Python
- Mac/Linux: Just rerun

### Issue: "Template not found"

**Solution:**
- Move `App_Final_Sample_Deck 6.pptx` to `templates/` folder
- Verify exact filename in `ppt_mapping.json`

---

## Verification Checklist

**After setup, verify:**

- [ ] Python dependencies installed (`pip install -r requirements.txt`)
- [ ] Excel file in `data/` folder
- [ ] Template in `templates/` folder
- [ ] `ppt_mapping.json` configured correctly
- [ ] Excel cells contain test data
- [ ] `python main.py` runs without errors
- [ ] Output PPT has correct data from Excel
- [ ] Template file unchanged after generation
- [ ] Can update Excel and regenerate PPT
- [ ] No code changes needed for data updates

---

## Daily Usage

After setup is complete, daily usage is simple:

```bash
# 1. Update Excel with new data
# 2. Run automation
python main.py

# 3. Download PPT from output/
# That's it!
```

---

## Next Steps

1. Complete all 10 steps above
2. Read [README.md](README.md) for detailed documentation
3. Explore optional features:
   - Flask web server (`app_server.py`)
   - Template inspector (`inspect_template.py`)
   - Advanced mappings (multiple sheets, complex data)

---

## Support

For issues:
1. Check logs in console output
2. Verify file paths and names
3. Run `inspect_template.py` to review structure
4. Check `ppt_mapping.json` syntax (use JSON validator)

**System is working correctly if:**
- Excel changes → PPT changes
- Template remains identical
- No code modifications needed
- Runs in < 1 second

---

Congratulations! Your automation system is now ready to use!

