# PowerPoint Automation System - Complete Guide

## Overview

This is a **production-ready, local-only** system that automatically generates PowerPoint presentations from Excel data. The system reads from an Excel file, applies the data to a PPT template, and outputs a fresh presentation without ever modifying the original template.

### Key Features
- ✅ **Fully automated** Excel to PPT conversion
- ✅ **Template-safe** - Original template never modified
- ✅ **Configuration-driven** - All mappings in external JSON file
- ✅ **Zero code changes** - Updates Excel data, system generates new PPT automatically
- ✅ **Production-ready** - Full logging, error handling, validation
- ✅ **Local-only** - No cloud, no AWS, no external dependencies

---

## Project Structure

```
ppt_auto/
│
├── data/
│   └── App_ppt_macro_config.xlsm          <- Your Excel data (READ-ONLY)
│
├── templates/
│   └── App_Final_Sample_Deck 6.pptx       <- Your template (NEVER MODIFIED)
│
├── output/
│   └── generated_ppt.pptx                 <- Generated output (NEW each run)
│
├── mappings/
│   └── ppt_mapping.json                   <- CONFIGURATION FILE (most important)
│
├── services/
│   ├── __init__.py                        <- Package init
│   ├── excel_reader.py                    <- Excel reading service
│   └── ppt_generator.py                   <- PPT generation service
│
├── main.py                                <- Entry point (RUN THIS)
├── requirements.txt                       <- Python dependencies
└── README.md                              <- This file
```

---

## How It Works

### 1. **Mapping Configuration** (ppt_mapping.json)

This is the **single source of truth** for all Excel-to-PPT connections. No hardcoding anywhere.

```json
{
  "metadata": {
    "excel_file": "data/App_ppt_macro_config.xlsm",
    "template_file": "templates/App_Final_Sample_Deck 6.pptx",
    "output_file": "output/generated_ppt.pptx"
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
          "description": "Title of presentation"
        }
      ]
    }
  ]
}
```

**What each field means:**
- `slide_index`: Which slide to update (0 = first slide)
- `placeholder_index`: Which text box on that slide (0 = first text box)
- `excel_sheet`: Which worksheet in your Excel file
- `excel_cell`: Which cell contains the data (A1, B2, C3, etc.)

### 2. **Excel Reader Service** (services/excel_reader.py)

Reads data from Excel dynamically:
- No hardcoded cell references
- Handles missing/empty cells safely
- Supports sheets, cells, ranges, columns
- Full validation and error handling

**How it works:**
```python
from services.excel_reader import ExcelReader

with ExcelReader("data/App_ppt_macro_config.xlsm") as reader:
    value = reader.get_cell_value("Sheet1", "A1")
    print(value)  # Prints whatever is in cell A1
```

### 3. **PPT Generator Service** (services/ppt_generator.py)

**This is the critical part that keeps your template safe:**

```
Template File (ORIGINAL) ──[COPY]──> Working Copy ──[UPDATE]──> Output File
                                  (Temporary)
```

**Process:**
1. Template is loaded (read-only)
2. A complete copy is made for editing
3. Working copy is updated with Excel data
4. Updated copy is saved as output
5. Original template is NEVER touched

```python
from services.ppt_generator import PPTGenerator

with PPTGenerator(
    template_path="templates/App_Final_Sample_Deck 6.pptx",
    output_path="output/generated_ppt.pptx"
) as generator:
    generator.create_working_copy()
    generator.update_slide_text(slide_index=0, placeholder_index=0, new_text="Hello")
    generator.save()
```

### 4. **Main Orchestrator** (main.py)

Coordinates the entire pipeline:
1. Validates files exist
2. Reads Excel data based on mapping
3. Generates PPT from template
4. Outputs final presentation

---

## Installation & Setup

### Step 1: Install Python Dependencies

```bash
pip install -r requirements.txt
```

This installs:
- `python-pptx` - PowerPoint manipulation
- `pandas` - Excel data handling
- `openpyxl` - Excel file reading

### Step 2: Place Your Files

Move your existing files to the correct directories:

```bash
cp "App_ppt_macro_config.xlsm" data/
cp "App_Final_Sample_Deck 6.pptx" templates/
```

### Step 3: Configure Mapping

Edit `mappings/ppt_mapping.json` to define how Excel maps to PPT:

```json
{
  "mappings": [
    {
      "id": "title_slide",
      "slide_index": 0,
      "elements": [
        {
          "type": "text",
          "placeholder_index": 0,
          "excel_sheet": "Sheet1",
          "excel_cell": "A1"
        }
      ]
    }
  ]
}
```

---

## Running the System

### Option 1: Command Line

```bash
python main.py
```

**Output:**
```
================================================================================
POWERPOINT AUTOMATION ENGINE INITIALIZED
================================================================================
...
✓ AUTOMATION COMPLETED SUCCESSFULLY
================================================================================
📄 Download your PPT: C:\Users\...\ppt_auto\output\generated_ppt.pptx
```

### Option 2: From Python Script

```python
from main import PPTAutoGenerator

engine = PPTAutoGenerator(config_path="mappings/ppt_mapping.json")
success = engine.run()

if success:
    output_file = engine.get_output_file()
    print(f"PPT ready: {output_file}")
```

### Option 3: Flask Web Server (Optional)

```python
from flask import Flask, send_file
from main import PPTAutoGenerator

app = Flask(__name__)

@app.route('/generate', methods=['GET'])
def generate_ppt():
    engine = PPTAutoGenerator()
    engine.run()
    output_file = engine.get_output_file()
    return send_file(str(output_file), as_attachment=True)

if __name__ == '__main__':
    app.run(port=5000)
```

Then visit: `http://localhost:5000/generate`

---

## Template Safety - How It Works

### The Template is NEVER Modified ✓

**Protection mechanisms:**

1. **Read-Only Loading**
   ```python
   self.template_prs = Presentation(str(self.template_path))
   # Template is loaded but never written to
   ```

2. **Working Copy Pattern**
   ```python
   shutil.copy2(template_path, temp_path)  # Create copy
   self.working_prs = Presentation(str(temp_path))  # Edit copy
   # Original stays untouched
   ```

3. **Separate Output Path**
   ```python
   self.working_prs.save(str(self.output_path))  # Save to OUTPUT folder
   # Does NOT overwrite template
   ```

4. **Verification**
   - Run the system 100 times
   - Check the template file - it hasn't changed
   - Only `output/generated_ppt.pptx` updates

---

## Configuration: Understanding ppt_mapping.json

### Minimal Example

```json
{
  "metadata": {
    "excel_file": "data/App_ppt_macro_config.xlsm",
    "template_file": "templates/App_Final_Sample_Deck 6.pptx",
    "output_file": "output/generated_ppt.pptx"
  },
  "mappings": [
    {
      "id": "slide_1",
      "slide_index": 0,
      "elements": [
        {
          "type": "text",
          "placeholder_index": 0,
          "excel_sheet": "Sheet1",
          "excel_cell": "A1"
        }
      ]
    }
  ]
}
```

### Full Example with Multiple Slides

```json
{
  "metadata": {
    "excel_file": "data/App_ppt_macro_config.xlsm",
    "template_file": "templates/App_Final_Sample_Deck 6.pptx",
    "output_file": "output/generated_ppt.pptx"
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
          "description": "Main Title"
        },
        {
          "type": "text",
          "placeholder_index": 1,
          "excel_sheet": "Sheet1",
          "excel_cell": "A2",
          "description": "Subtitle"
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
          "excel_cell": "B5",
          "description": "Content Title"
        },
        {
          "type": "text",
          "placeholder_index": 1,
          "excel_sheet": "Sheet1",
          "excel_cell": "B6",
          "description": "Content Body"
        }
      ]
    }
  ]
}
```

### How to Find Placeholder Indices

1. Open your template PPT in PowerPoint
2. Click on each text box
3. Note the order (first = 0, second = 1, etc.)
4. Use those indices in your mapping

Example:
- Slide 2 has 3 text boxes:
  - Box 1 (title) → `placeholder_index: 0`
  - Box 2 (subtitle) → `placeholder_index: 1`
  - Box 3 (content) → `placeholder_index: 2`

---

## Excel Data Format

Your Excel file (`data/App_ppt_macro_config.xlsm`) should be structured simply:

| A | B | C |
|---|---|---|
| **Presentation Title** | Department | Date |
| **Slide 1 Title** | Overview Data | Updates |
| Slide 1 Content | ... | ... |

The system reads cell values and inserts them into the PPT. Empty cells are handled safely.

---

## Automation Workflow - Day-to-Day

### Day 1: Initial Setup ✓
1. Create mapping in `ppt_mapping.json`
2. Run `python main.py`
3. Check `output/generated_ppt.pptx`

### Day 2: Update Excel
1. Update data in `data/App_ppt_macro_config.xlsm`
2. Save Excel file
3. Run `python main.py`
4. New PPT generated automatically

### Day 100: Still Works
1. Update Excel with new data
2. Run `python main.py`
3. Template unchanged
4. New PPT generated
5. NO code changes needed

---

## Logging & Debugging

### View Detailed Logs

The system logs everything:
```
2026-02-09 10:30:45 - root - INFO - POWERPOINT AUTOMATION ENGINE INITIALIZED
2026-02-09 10:30:45 - root - INFO - Mapping loaded from: mappings/ppt_mapping.json
2026-02-09 10:30:45 - root - INFO - ✓ Excel file found: data/App_ppt_macro_config.xlsm
2026-02-09 10:30:45 - root - INFO - ✓ Excel data extracted successfully
```

### Common Issues

**Issue: "Cell A1 is empty"**
```
Solution: Check mapping points to correct cell with data
```

**Issue: "Placeholder index out of range"**
```
Solution: Recount text boxes on slide (index = position - 1)
```

**Issue: "Template not found"**
```
Solution: Verify template file in templates/ folder
```

---

## Services Architecture

### excel_reader.py

**Class:** `ExcelReader`

**Methods:**
- `get_cell_value(sheet, cell)` → Single cell value
- `get_range_values(sheet, start, end)` → 2D array
- `get_table_data(sheet)` → Pandas DataFrame
- `get_column_values(sheet, column)` → List
- `validate_sheet_and_cell(sheet, cell)` → Boolean

**Always closes properly:**
```python
with ExcelReader("file.xlsx") as reader:
    data = reader.get_cell_value("Sheet1", "A1")
# Automatically closes
```

### ppt_generator.py

**Class:** `PPTGenerator`

**Methods:**
- `create_working_copy()` → Initialize working copy
- `update_slide_text(slide, placeholder, text)` → Update text
- `update_table_cell(slide, table, row, col, text)` → Update table
- `generate(data, mapping)` → Full pipeline
- `save()` → Write to output

**Always safe:**
```python
with PPTGenerator(template, output) as generator:
    generator.generate(data, mapping)
# Template never modified
```

---

## Advanced Usage

### Custom Cell References

You can use any Excel cell reference:
```json
{
  "excel_sheet": "Sheet1",
  "excel_cell": "A1"
}
```

Supported formats:
- `A1` - Single column
- `AA1` - Double column
- `Z99` - Far cells
- Any valid Excel reference

### Multiple Sheets

```json
{
  "mappings": [
    {
      "id": "slide_1",
      "slide_index": 0,
      "elements": [
        {
          "excel_sheet": "Sheet1",
          "excel_cell": "A1"
        }
      ]
    },
    {
      "id": "slide_2",
      "slide_index": 1,
      "elements": [
        {
          "excel_sheet": "Summary",
          "excel_cell": "B5"
        }
      ]
    }
  ]
}
```

### Error Handling

The system gracefully handles:
- Missing cells → Uses empty string ""
- Missing sheets → Logs warning, continues
- Missing template → Clear error message
- Corrupted Excel → Exception with details

---

## File Integrity Verification

### Verify Template Not Modified

```python
import hashlib
import os

# Get file hash before
hash_before = hashlib.md5(open("templates/App_Final_Sample_Deck 6.pptx", 'rb').read()).hexdigest()

# Run automation
os.system("python main.py")

# Get file hash after
hash_after = hashlib.md5(open("templates/App_Final_Sample_Deck 6.pptx", 'rb').read()).hexdigest()

assert hash_before == hash_after, "Template was modified!"
print("✓ Template integrity verified")
```

---

## Performance

- Reading Excel: ~100ms (depends on file size)
- Copying template: ~50-200ms
- Updating presentation: ~100-300ms
- Total time: **< 1 second** for typical presentations

---

## Troubleshooting

### Python not found
```bash
# Windows
python main.py

# Or use full path
C:\Python39\python.exe main.py
```

### Dependencies not installed
```bash
pip install -r requirements.txt --upgrade
```

### Template not found
```bash
# Check file exists and path is correct
ls templates/
```

### Excel file locked
```bash
# Close Excel before running, or:
# Windows: Restart Python
```

---

## Next Steps

1. **Install dependencies**: `pip install -r requirements.txt`
2. **Move files**: Place Excel in `data/`, template in `templates/`
3. **Configure mapping**: Edit `mappings/ppt_mapping.json`
4. **Run**: `python main.py`
5. **Get output**: Check `output/generated_ppt.pptx`

---

## Support & Maintenance

This system is:
- ✅ **Self-contained** - No external APIs
- ✅ **Maintainable** - Clear code structure
- ✅ **Debuggable** - Comprehensive logging
- ✅ **Extensible** - Easy to add features
- ✅ **Production-ready** - Error handling, validation

### Future Enhancements
- [ ] Schedule automated generation
- [ ] Email generated PPTs
- [ ] Web dashboard
- [ ] Table data mapping
- [ ] Image insertion
- [ ] Dynamic slide creation

---

## Summary

**You now have:**
- ✅ A complete automation system
- ✅ Template protection mechanism
- ✅ Configuration-based mapping
- ✅ Full logging and validation
- ✅ Production-ready code

**To use it:**
1. Update Excel data
2. Run `python main.py`
3. Download PPT from `output/`
4. Repeat anytime Excel changes

**No code changes ever needed.**

