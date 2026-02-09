# PRE-FLIGHT CHECKLIST - Ready to Launch?

Use this checklist to verify everything is set up correctly before running the system.

---

## Installation Checklist

- [ ] Python 3.8+ installed
  ```bash
  python --version  # Should be 3.8 or higher
  ```

- [ ] pip is available
  ```bash
  pip --version  # Should show version
  ```

- [ ] Dependencies installed
  ```bash
  pip install -r requirements.txt
  ```

- [ ] All packages installed successfully
  ```bash
  pip list | grep -E "python-pptx|pandas|openpyxl"
  ```

---

## File Structure Checklist

- [ ] Correct working directory
  ```bash
  pwd  # Should show ppt_auto folder
  ls   # Should show main.py, requirements.txt, etc.
  ```

- [ ] Excel file in correct location
  ```bash
  # Windows PowerShell
  Test-Path "data/App_ppt_macro_config.xlsm"  # Should be True
  
  # Mac/Linux
  ls -la data/App_ppt_macro_config.xlsm  # Should exist
  ```

- [ ] Template in correct location
  ```bash
  # Windows PowerShell
  Test-Path "templates/App_Final_Sample_Deck 6.pptx"  # Should be True
  
  # Mac/Linux
  ls -la templates/App_Final_Sample_Deck 6.pptx  # Should exist
  ```

- [ ] Output folder exists
  ```bash
  # Windows PowerShell
  Test-Path "output/"  # Should be True
  
  # Mac/Linux
  ls -la output/  # Should exist (empty is OK)
  ```

- [ ] Mapping configuration exists
  ```bash
  # Windows PowerShell
  Test-Path "mappings/ppt_mapping.json"  # Should be True
  
  # Mac/Linux
  ls -la mappings/ppt_mapping.json  # Should exist
  ```

- [ ] Services directory complete
  ```bash
  ls -la services/
  # Should show: __init__.py, excel_reader.py, ppt_generator.py
  ```

---

## Configuration Checklist

- [ ] `ppt_mapping.json` has valid JSON
  ```bash
  python -c "import json; json.load(open('mappings/ppt_mapping.json'))"
  # Should show no errors
  ```

- [ ] Metadata section complete in mapping
  ```json
  "metadata": {
    "excel_file": "data/App_ppt_macro_config.xlsm",
    "template_file": "templates/App_Final_Sample_Deck 6.pptx",
    "output_file": "output/generated_ppt.pptx"
  }
  ```

- [ ] At least one mapping configured
  ```json
  "mappings": [
    {
      "id": "...",
      "slide_index": ...,
      "elements": [...]
    }
  ]
  ```

- [ ] Know template structure
  ```bash
  python inspect_template.py
  # Note the slide indices and placeholder indices
  ```

- [ ] Placeholder indices are correct
  - Count text boxes on each slide
  - Indices should match (0, 1, 2, etc.)
  - No gaps allowed

- [ ] Excel sheet names match mapping
  - Check actual sheet names in Excel
  - Match exactly in mapping (case-sensitive)

- [ ] Excel cells contain data
  - Open Excel file
  - Verify cells referenced in mapping have data
  - Empty cells are OK but will be blank in PPT

---

## Pre-Runtime Validation

- [ ] Can read Excel
  ```bash
  python -c "
  from services.excel_reader import ExcelReader
  with ExcelReader('data/App_ppt_macro_config.xlsm') as r:
      print('Sheets:', r.get_sheet_names())
  "
  # Should show available sheets
  ```

- [ ] Can load template
  ```bash
  python -c "
  from pptx import Presentation
  prs = Presentation('templates/App_Final_Sample_Deck 6.pptx')
  print(f'Slides: {len(prs.slides)}')
  "
  # Should show slide count
  ```

- [ ] Can load mapping
  ```bash
  python -c "
  import json
  with open('mappings/ppt_mapping.json') as f:
      config = json.load(f)
  print(f'Mappings: {len(config[\"mappings\"])}')
  "
  # Should show mapping count
  ```

- [ ] No syntax errors in code
  ```bash
  python -m py_compile main.py services/excel_reader.py services/ppt_generator.py
  # Should complete without errors
  ```

---

## Excel Data Checklist

- [ ] Excel file is closed
  - Close Excel if open
  - System reads closed files only

- [ ] Excel cells have correct data
  - Check A1, B1, etc. referenced in mapping
  - Data should be text or numbers
  - Special characters are OK (Unicode supported)

- [ ] Sheet names are correct
  - Default is "Sheet1"
  - Check if yours is different
  - Update mapping if needed

- [ ] No formulas causing issues
  - Formulas should calculate correctly
  - Complex formulas may be slow

- [ ] File size is reasonable
  - < 50MB is ideal
  - Large files may slow system

---

## Template Checklist

- [ ] Template opens in PowerPoint
  - Open manually to verify
  - Should have no errors

- [ ] Slide count matches mapping
  - Count slides in PowerPoint
  - Mapping slide_index should be 0 to (count-1)

- [ ] Text boxes exist at indices
  - Go to each slide in mapping
  - Count text boxes (in order)
  - Indices should exist

- [ ] Template has no macro issues
  - .pptx doesn't execute macros anyway
  - But check if opens cleanly

- [ ] File is readable
  - Right-click → Properties → Check not "Read-only"
  - Template should be readable (not executable)

---

## System Readiness Checklist

- [ ] All checks above passed
- [ ] No error messages in validation
- [ ] Excel data ready
- [ ] Template ready
- [ ] Mapping configured
- [ ] Dependencies installed

---

## Final Check: Run Test

```bash
# Single command test
python main.py
```

**Expected output:**
```
================================================================================
POWERPOINT AUTOMATION ENGINE INITIALIZED
================================================================================
...
✓ AUTOMATION COMPLETED SUCCESSFULLY
================================================================================
📄 Download your PPT: C:\...\output\generated_ppt.pptx
```

**If you see this ✓ you're ready to go!**

---

## Issues Found? Fix Them

If any checks failed:

1. **Installation issues** → Read [SETUP_GUIDE.md](SETUP_GUIDE.md)
2. **File location issues** → Move files to correct folders
3. **Configuration issues** → Update `ppt_mapping.json`
4. **Data issues** → Add data to Excel cells
5. **Template issues** → Fix or recreate template
6. **Still stuck?** → Check [TROUBLESHOOTING.md](TROUBLESHOOTING.md)

---

## Success Indicators

If you see all of these, you're 100% ready:

✓ Python version ≥ 3.8
✓ All files in correct locations
✓ Valid JSON in mapping file
✓ Placeholder indices match template
✓ Excel cells have data
✓ Template opens without errors
✓ `python main.py` completes successfully
✓ Output file is generated
✓ Output file opens in PowerPoint
✓ Data from Excel appears in PPT

---

## Daily Pre-Flight

Before generating PPT each day:

- [ ] Excel file closed (not locked)
- [ ] Excel data updated
- [ ] Output folder empty (previous PPT can be deleted)
- [ ] Template unchanged since last use
- [ ] Mapping configuration correct

---

## Troubleshooting Checklist

### If `python main.py` fails:

1. [ ] Try again (network/timing glitches)
2. [ ] Check error message carefully
3. [ ] Cross-reference with [TROUBLESHOOTING.md](TROUBLESHOOTING.md)
4. [ ] Test individual components:
   - [ ] Test Excel reader
   - [ ] Test template loading
   - [ ] Test JSON parsing
5. [ ] Check file permissions
6. [ ] Try with simpler mapping (just one placeholder)

### If PPT has wrong data:

1. [ ] Verify mapping is correct
2. [ ] Check placeholder indices
3. [ ] Verify Excel cells have correct data
4. [ ] Run `python inspect_template.py`
5. [ ] Update mapping based on output

### If PPT is corrupted:

1. [ ] Delete output PPT
2. [ ] Verify template opens in PowerPoint
3. [ ] Simplify mapping (fewer placeholders)
4. [ ] Try again: `python main.py`

---

## Performance Checklist

System should complete in < 1 second:

- [ ] < 0.5s: Excellent
- [ ] 0.5-1.0s: Good
- [ ] 1-2s: Acceptable
- [ ] > 2s: Investigate
  - Close other applications
  - Check file sizes
  - Check disk space

---

## Production Readiness Checklist

Before deploying in production:

- [ ] All checks above passed
- [ ] Tested with real data
- [ ] Tested with multiple runs
- [ ] Tested on target machine
- [ ] Tested error conditions
- [ ] Backup of template created
- [ ] Backup of Excel created
- [ ] Deployment procedure documented
- [ ] Support plan in place

---

## Documentation Review

Before going live:

- [ ] Read [README.md](README.md) - Know system capabilities
- [ ] Read [ARCHITECTURE.md](ARCHITECTURE.md) - Understand design
- [ ] Read [EXAMPLES.md](EXAMPLES.md) - See similar use cases
- [ ] Keep [TROUBLESHOOTING.md](TROUBLESHOOTING.md) handy
- [ ] Bookmark [INDEX.md](INDEX.md) - Quick navigation

---

## You're Ready!

If you've checked all boxes above, you're ready to:

1. Run `python main.py` anytime
2. Update Excel data anytime
3. Generate new PPT anytime
4. Share PPT with confidence

**Congratulations! Your automation system is live!**

---

## Quick Recheck (30 seconds)

Before every use, do this quick check:

```bash
# 1. Check you're in the right folder
pwd

# 2. Check files exist
ls data/App_ppt_macro_config.xlsm
ls templates/App_Final_Sample_Deck 6.pptx
ls mappings/ppt_mapping.json

# 3. Run the system
python main.py

# 4. Check output
ls -lah output/generated_ppt.pptx
```

All good? ✓ You're ready to fly!

