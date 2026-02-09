# TROUBLESHOOTING - Complete Problem Solver

This guide covers every common issue and how to fix it.

---

## Installation Issues

### Issue: "pip: command not found"

**Symptoms:**
```
pip: command not found
```

**Solution 1: Use python -m**
```bash
python -m pip install -r requirements.txt
```

**Solution 2: Check Python installation**
```bash
python --version
```

Should show version 3.8+

**Solution 3: Reinstall Python**
- Download from python.org
- Check "Add Python to PATH" during installation
- Restart terminal

---

### Issue: "Python version too old"

**Symptoms:**
```
Python 3.6 (requires 3.8+)
```

**Solution:**
```bash
# Check version
python --version

# If < 3.8:
# Download Python 3.8+ from python.org
# Uninstall old version
# Install new version
# Restart terminal

# Verify
python --version
```

---

### Issue: Permission Denied (Mac/Linux)

**Symptoms:**
```
Permission denied while trying to install
```

**Solution 1: Use --user flag**
```bash
pip install -r requirements.txt --user
```

**Solution 2: Use virtual environment**
```bash
python -m venv venv
source venv/bin/activate  # Mac/Linux
pip install -r requirements.txt
```

**Solution 3: Use sudo (last resort)**
```bash
sudo pip install -r requirements.txt
```

---

## File Issues

### Issue: "FileNotFoundError: Excel file not found"

**Symptoms:**
```
FileNotFoundError: [Errno 2] No such file or directory: 'data/App_ppt_macro_config.xlsm'
```

**Solutions:**

1. **Check file exists**
   ```bash
   # Windows PowerShell
   Test-Path "data/App_ppt_macro_config.xlsm"
   
   # Mac/Linux
   ls -la data/
   ```

2. **File is in wrong location**
   - Move `App_ppt_macro_config.xlsm` to `data/` folder
   ```bash
   cp "App_ppt_macro_config.xlsm" data/
   ```

3. **Check mapping configuration**
   Open `mappings/ppt_mapping.json`
   ```json
   "excel_file": "data/App_ppt_macro_config.xlsm"  // Must match actual location
   ```

4. **Check working directory**
   ```bash
   # Ensure you're in the project root
   pwd  # Shows current directory
   ls   # Should see main.py, data/, templates/, etc.
   ```

---

### Issue: "FileNotFoundError: Template not found"

**Symptoms:**
```
FileNotFoundError: [Errno 2] No such file or directory: 'templates/App_Final_Sample_Deck 6.pptx'
```

**Solutions:**

1. **Check file exists**
   ```bash
   ls -la templates/
   ```

2. **File is in wrong location**
   - Move template to `templates/` folder
   ```bash
   cp "App_Final_Sample_Deck 6.pptx" templates/
   ```

3. **Check filename exactly**
   - PowerPoint files may have hidden spaces/characters
   - Run: `ls templates/` 
   - Copy exact name to mapping file

4. **Check mapping configuration**
   ```json
   "template_file": "templates/App_Final_Sample_Deck 6.pptx"  // Exact match required
   ```

---

### Issue: "Excel file is locked"

**Symptoms:**
```
PermissionError: [Errno 13] Permission denied: 'data/App_ppt_macro_config.xlsm'
```

**Solutions:**

1. **Close Excel**
   - Close the file in Excel
   - Wait 2 seconds
   - Try again

2. **Check for locks (Windows)**
   ```powershell
   # Force close Excel
   Get-Process excel | Stop-Process -Force
   
   # Try again
   python main.py
   ```

3. **Check for locks (Mac/Linux)**
   ```bash
   # Find Excel process
   ps aux | grep Excel
   
   # Or just restart the system
   ```

4. **Copy file before using**
   ```bash
   cp data/App_ppt_macro_config.xlsm data/temp_copy.xlsm
   # Edit temp_copy.json to use temp_copy.xlsm
   # Run system
   ```

---

## Runtime Issues

### Issue: Module not found errors

**Symptoms:**
```
ModuleNotFoundError: No module named 'pptx'
ModuleNotFoundError: No module named 'openpyxl'
ModuleNotFoundError: No module named 'pandas'
```

**Solution:**
```bash
# Install all dependencies
pip install -r requirements.txt

# If still not working
pip install --upgrade -r requirements.txt

# Verify installed
pip list | grep python-pptx
```

---

### Issue: Placeholder index out of range

**Symptoms:**
```
WARNING: Placeholder index 5 out of range on slide 0
```

**This means:**
- You're trying to update placeholder that doesn't exist
- Count text boxes on that slide wrong

**Solution:**

1. **Understand template structure**
   ```bash
   python inspect_template.py
   ```
   Shows all placeholders on each slide

2. **Count correctly**
   - Slide 0 = First slide (not visible in PowerPoint slide sorter as "Slide 0", but it is internally)
   - Placeholder 0 = First text box on that slide
   - Placeholder 1 = Second text box
   - etc.

3. **Update mapping**
   Edit `ppt_mapping.json`:
   ```json
   {
     "placeholder_index": 0,  // Only 0, 1, 2... for boxes that exist
     ...
   }
   ```

4. **Verify by running**
   ```bash
   python inspect_template.py
   ```

**Example:**
```
SLIDE 0:
  [0] Title 1
  [1] Subtitle 2

SLIDE 1:
  [0] Title 1
  [1] Body Text Box

Don't use placeholder_index: 2 on Slide 0 (doesn't exist!)
Don't use placeholder_index: 3 on Slide 1 (doesn't exist!)
```

---

### Issue: "Sheet not found" error

**Symptoms:**
```
ValueError: Sheet not found: Sheet1
```

**Solutions:**

1. **Check sheet name**
   ```bash
   python -c "
   from services.excel_reader import ExcelReader
   with ExcelReader('data/App_ppt_macro_config.xlsm') as r:
       print('Available sheets:', r.get_sheet_names())
   "
   ```

2. **Update mapping with correct sheet name**
   ```json
   {
     "excel_sheet": "Summary"  // If that's the actual sheet name
   }
   ```

3. **Common issues:**
   - Sheet name has spaces: `"Sheet 1"` (not `"Sheet1"`)
   - Sheet name is number: `"1"` (not `"Sheet1"`)
   - Case sensitive: `"summary"` vs `"Summary"`

---

### Issue: Cell is empty

**Symptoms:**
```
WARNING: Cell A1 in sheet 'Sheet1' is empty
```

**This is OK!**
- System handles empty cells gracefully
- Empty cells become blank text in PPT
- No error, just warning

**Not OK if:**
- You expect data there
- PPT slide is blank when it shouldn't be

**Solution:**
1. Open Excel file
2. Put data in cell A1
3. Save file
4. Run: `python main.py`

---

### Issue: JSON Syntax Error

**Symptoms:**
```
json.decoder.JSONDecodeError: Expecting property name enclosed in double quotes
```

**This means:**
- Your `ppt_mapping.json` has invalid JSON

**Solution:**

1. **Validate JSON**
   - Use online JSON validator: jsonlint.com
   - Paste your JSON
   - Fix errors shown

2. **Common mistakes:**
   - Single quotes instead of double quotes
   - Trailing comma: `"cell": "A1",` (comma before `}`)
   - Missing comma between properties
   - Unescaped quotes in strings

3. **Example WRONG:**
   ```json
   {
     "excel_cell": "A1",  // ← Trailing comma!
   }
   ```

4. **Example RIGHT:**
   ```json
   {
     "excel_cell": "A1"  // No comma before closing }
   }
   ```

5. **Use online editor**
   - VSCode: Built-in JSON validation
   - jsonlint.com: Paste and validate

---

## Output Issues

### Issue: Output folder missing

**Symptoms:**
```
Output file not created
```

**Solution:**

1. **Create output folder**
   ```bash
   mkdir output
   ```

2. **Verify it exists**
   ```bash
   ls -la output/
   ```

3. **Check write permissions**
   ```bash
   # Try creating a file
   touch output/test.txt
   ```

4. **Check mapping path**
   ```json
   "output_file": "output/generated_ppt.pptx"
   ```

---

### Issue: "Output file not created" error

**Symptoms:**
```
ERROR: Output file not created
```

**Usually means:**
- PPT generation failed
- Check logs above this error

**Solutions:**

1. **Check for earlier errors**
   - Look at all console output
   - Find the actual error message

2. **Verify template is valid**
   - Open in PowerPoint
   - Should work without errors

3. **Verify Excel data is readable**
   ```bash
   python -c "
   from services.excel_reader import ExcelReader
   with ExcelReader('data/App_ppt_macro_config.xlsm') as r:
       print(r.get_cell_value('Sheet1', 'A1'))
   "
   ```

4. **Try simpler mapping**
   - Update just one placeholder first
   - Verify it works
   - Add more gradually

---

### Issue: PPT file is corrupted

**Symptoms:**
- PPT won't open in PowerPoint
- Or opens with errors

**Solutions:**

1. **Delete and regenerate**
   ```bash
   rm output/generated_ppt.pptx
   python main.py
   ```

2. **Check template is valid**
   - Open template in PowerPoint
   - Should open without errors
   - Save and close

3. **Simplify Excel data**
   - Remove special characters
   - Use simple text
   - Try again

4. **Try different output filename**
   Update mapping:
   ```json
   "output_file": "output/test_ppt.pptx"
   ```

---

## Performance Issues

### Issue: System too slow

**Symptoms:**
- Takes > 5 seconds to generate

**Not normal.** Usually < 1 second.

**Solutions:**

1. **Close other applications**
   - Especially Excel
   - Free up RAM

2. **Check file sizes**
   ```bash
   # Windows PowerShell
   (Get-Item "data/App_ppt_macro_config.xlsm").Length
   
   # Mac/Linux
   ls -lh data/App_ppt_macro_config.xlsm
   ```
   - If > 50MB, file is large
   - Consider splitting into smaller files

3. **Check template size**
   - Large templates = slower generation
   - Simplify template if possible

4. **Use SSD**
   - Generate on SSD (faster than HDD)
   - Not usually the issue

---

## Platform-Specific Issues

### Windows Issues

**Issue: Long filename error**

**Symptoms:**
```
OSError: [Errno 123] Filename too long
```

**Solution:**
- Windows has 260 character path limit
- Use shorter folder names
- Or enable long paths:
  ```powershell
  New-ItemProperty -Path "HKLM:\SYSTEM\CurrentControlSet\Control\FileSystem" -Name "LongPathsEnabled" -Value 1 -PropertyType DWORD -Force
  ```

**Issue: Backslash in path**

**Symptoms:**
```
Invalid path: c:\Users\...\file.xlsx
```

**Solution:**
- Use forward slashes: `data/file.xlsx`
- Or escape backslashes: `data\\file.xlsx`
- Or use raw strings: `r"data\file.xlsx"`

---

### Mac Issues

**Issue: Permission denied**

**Symptoms:**
```
PermissionError: [Errno 13] Permission denied
```

**Solution:**
```bash
chmod +x main.py
python main.py
```

**Issue: M1/M2 chip compatibility**

**Symptoms:**
- Some packages don't work on ARM

**Solution:**
```bash
# Use native Python (not Intel)
# Or use conda for compatibility
conda create -n pptx python=3.9
conda activate pptx
pip install -r requirements.txt
```

---

### Linux Issues

**Issue: No display for GUI apps**

**Symptoms:**
- Can't open Excel or PowerPoint

**Solution:**
- System is command-line only
- That's fine! System doesn't need GUI
- Just run: `python main.py`

---

## Debug Mode

### Enable Detailed Logging

**Add to top of main.py:**
```python
import logging
logging.basicConfig(level=logging.DEBUG)  # Show everything
```

**Now rerun:**
```bash
python main.py
```

**You'll see:**
- Every cell read
- Every update made
- All warnings and errors
- Helpful for diagnostics

---

## Testing Fix

### Test Excel Reader
```bash
python -c "
from services.excel_reader import ExcelReader
with ExcelReader('data/App_ppt_macro_config.xlsm') as reader:
    print('Sheets:', reader.get_sheet_names())
    print('A1:', reader.get_cell_value('Sheet1', 'A1'))
"
```

### Test Template Loading
```bash
python -c "
from pptx import Presentation
prs = Presentation('templates/App_Final_Sample_Deck 6.pptx')
print('Slides:', len(prs.slides))
for i, slide in enumerate(prs.slides):
    shapes = [s for s in slide.shapes if hasattr(s, 'text_frame')]
    print(f'  Slide {i}: {len(shapes)} text shapes')
"
```

### Test Mapping JSON
```bash
python -c "
import json
with open('mappings/ppt_mapping.json') as f:
    config = json.load(f)
    print('Valid JSON')
    print('Mappings:', len(config['mappings']))
"
```

---

## Getting Help

If issue not listed here:

1. **Check logs carefully**
   - Read entire error message
   - Search for keywords: error, warning, failed

2. **Run diagnostic**
   ```bash
   python -c "
   from services.excel_reader import ExcelReader
   from services.ppt_generator import PPTGenerator
   from pathlib import Path
   
   print('✓ Imports work')
   print('✓ Excel exists:', Path('data/App_ppt_macro_config.xlsm').exists())
   print('✓ Template exists:', Path('templates/App_Final_Sample_Deck 6.pptx').exists())
   "
   ```

3. **Simplify problem**
   - Remove optional parts
   - Test basic functionality
   - Add back one thing at a time

4. **Check documentation**
   - README.md
   - EXAMPLES.md
   - ARCHITECTURE.md

---

## Quick Reference: Common Fixes

| Issue | Quick Fix |
|-------|-----------|
| Module not found | `pip install -r requirements.txt` |
| File not found | Move file to correct folder |
| Excel locked | Close Excel and try again |
| Placeholder index error | Run `python inspect_template.py` |
| JSON syntax error | Paste JSON into jsonlint.com |
| Excel is empty | Add data to cells |
| Slow generation | Close other apps, check file sizes |
| PPT corrupted | Delete output, regenerate |

---

## Summary

**Most issues fall into these categories:**

1. **Installation** → `pip install -r requirements.txt`
2. **File paths** → Make sure files in right folders
3. **Configuration** → Check mapping JSON syntax and indices
4. **Excel data** → Ensure cells have data
5. **Permissions** → Close files, check write access

**If stuck:**
1. Read error message carefully
2. Check the relevant section above
3. Test with simple example
4. Back up working version
5. Change one thing at a time

**Remember:** The system is robust and handles most errors gracefully. If something seems broken, re-read the main docs!

