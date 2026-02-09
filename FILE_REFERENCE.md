# FILE-BY-FILE EXPLANATION - Complete Breakdown

This document explains the purpose and function of every file in the system.

---

## Project Root Files

### `main.py` - THE ENTRY POINT
**Purpose:** Orchestrates the entire automation pipeline
**Size:** ~350 lines
**Key Class:** `PPTAutoGenerator`

**What it does:**
1. Loads mapping configuration from JSON
2. Validates that Excel and template files exist
3. Calls Excel reader to extract data
4. Calls PPT generator to create output
5. Returns result path to user
6. Provides user-friendly logging and feedback

**When to use:**
```bash
python main.py
```

**Key Methods:**
- `__init__()` - Load configuration
- `validate_files()` - Check prerequisites
- `read_excel_data()` - Extract Excel data
- `generate_presentation()` - Create PPT
- `run()` - Execute complete pipeline

**Why it exists:**
- Single entry point for user
- Coordinates all services
- Provides clear logging
- Handles errors gracefully

**Never modify:** Unless adding new features

---

### `requirements.txt` - DEPENDENCIES
**Purpose:** List all Python packages needed
**Format:** Pip requirements file

**Content:**
```
python-pptx==0.6.21      # PowerPoint manipulation
pandas==2.0.3            # Excel data reading (optional)
openpyxl==3.1.2          # Excel file format support
```

**When to use:**
```bash
pip install -r requirements.txt
```

**Why it exists:**
- Ensures all necessary packages installed
- Specifies exact versions (reproducibility)
- Easy to share project with others
- New developer? Just run this

**Never modify:** Unless upgrading packages

---

### `README.md` - MAIN DOCUMENTATION
**Purpose:** Complete system documentation
**Size:** ~1200 lines

**Sections:**
1. **Overview** - What the system does
2. **Project Structure** - Folder organization
3. **How It Works** - Explanation of components
4. **Installation** - Setup instructions
5. **Usage** - How to run it
6. **Template Safety** - How template protection works
7. **Configuration** - Mapping file explanation
8. **Excel Data Format** - How to structure data
9. **Workflow** - Day-to-day usage
10. **Logging** - Understanding output
11. **Services** - Component documentation
12. **Advanced Usage** - Complex scenarios
13. **Troubleshooting** - Common issues

**When to read:**
- First time setup
- Understanding the system
- Troubleshooting issues
- Advanced usage

**Never modify:** Unless documentation needs updating

---

### `QUICKSTART.md` - FAST SETUP GUIDE
**Purpose:** Get running in 2 minutes
**Size:** ~150 lines
**Audience:** Users who want immediate results

**Sections:**
1. Step 1-4: Basic setup
2. Troubleshooting
3. Quick reference

**When to use:**
- First time users who don't want long docs
- Quick reference for setup steps

**Never modify:** Unless improving clarity

---

### `SETUP_GUIDE.md` - DETAILED WALKTHROUGH
**Purpose:** Step-by-step setup process
**Size:** ~500 lines
**Audience:** Users who prefer detailed instructions

**Sections:**
1. Prerequisites
2. Step 1-10: Detailed setup with explanations
3. Verification checklist
4. Daily usage
5. Support

**When to use:**
- Setting up for the first time
- Need detailed explanations
- Prefer step-by-step instructions

**Never modify:** Unless clarifying steps

---

### `ARCHITECTURE.md` - TECHNICAL DESIGN
**Purpose:** Explain how system works internally
**Size:** ~600 lines
**Audience:** Developers, architects

**Sections:**
1. Flow diagram
2. Component architecture
3. Data flow examples
4. Error handling strategy
5. Logging architecture
6. Performance characteristics
7. Security considerations
8. Testing strategy
9. Deployment checklist

**When to read:**
- Understanding system internals
- Contributing code
- Extending functionality
- Performance optimization
- Security review

**Never modify:** Unless describing new features

---

### `EXAMPLES.md` - REAL-WORLD USAGE
**Purpose:** Practical scenarios and configurations
**Size:** ~700 lines
**Audience:** All users

**Sections:**
1. Example 1: Simple title + subtitle
2. Example 2: Multi-slide report
3. Example 3: Multiple Excel sheets
4. Example 4: Education materials
5. Example 5: Sales proposals
6. Example 6: Custom mappings
7. Example 7: Automated daily reports
8. Example 8: Error handling
9. Checklist for creating your own
10. Success criteria

**When to use:**
- Looking for similar use case
- Understanding mapping configuration
- Seeing real-world examples
- Learning best practices

**Never modify:** Unless adding new examples

---

### `.gitignore` - GIT CONFIGURATION (Optional)
**Purpose:** Tell Git which files to ignore
**Should contain:**
```
output/
.temp_presentation.pptx
__pycache__/
*.pyc
data/
templates/
```

**Why it exists:**
- Don't commit generated files
- Don't commit large binary files
- Keep repo clean
- Prevent accidental uploads

---

## Services Directory (`services/`)

### `services/__init__.py` - PACKAGE INITIALIZATION
**Purpose:** Make services a Python package
**Size:** ~15 lines

**Content:**
```python
from .excel_reader import ExcelReader, read_excel_for_mapping
from .ppt_generator import PPTGenerator, generate_ppt

__all__ = [...]
```

**Why it exists:**
- Enables `from services import ExcelReader`
- Professional package structure
- Explicit public API

**Never modify:** Unless changing imports

---

### `services/excel_reader.py` - EXCEL DATA EXTRACTION
**Purpose:** Read data from Excel files dynamically
**Size:** ~300 lines
**Key Class:** `ExcelReader`

**What it does:**
1. Opens Excel file (safe, read-only)
2. Reads cells by reference (A1, B2, etc.)
3. Returns values without modification
4. Handles missing cells gracefully
5. Validates sheet and cell existence
6. Closes file properly

**Key Methods:**
```python
get_cell_value(sheet, cell)        # "A1" → "Value"
get_range_values(sheet, start, end) # 2D array
get_table_data(sheet)              # DataFrame
get_column_values(sheet, column)   # List
validate_sheet_and_cell(sheet, cell) # Boolean
```

**Why it exists:**
- Separates Excel reading from PPT generation
- Reusable component
- Easy to test
- No hardcoded cell references
- Handles both .xlsx and .xlsm

**Modify when:**
- Need to read from different format
- Want to add validation
- Need different data transformation

---

### `services/ppt_generator.py` - PPT GENERATION & TEMPLATE PROTECTION
**Purpose:** Generate PPT without modifying template
**Size:** ~350 lines
**Key Class:** `PPTGenerator`

**What it does:**
1. Loads template (read-only)
2. Creates working copy of template
3. Updates text in slides
4. Saves to output folder
5. Original template NEVER modified

**Key Methods:**
```python
create_working_copy()                     # Make editable copy
update_slide_text(slide, placeholder, text) # Update text box
update_table_cell(slide, table, row, col, text) # Update table
update_from_mapping(data, mapping)        # Apply all mappings
generate(data, mapping)                   # Complete pipeline
save()                                    # Write to disk
```

**Why this is critical:**

The template protection mechanism:
```python
# NEVER MODIFY ORIGINAL
self.template_prs = Presentation(template_path)

# CREATE COPY FOR EDITING
shutil.copy2(template_path, temp_path)
self.working_prs = Presentation(str(temp_path))

# MODIFY COPY
self.working_prs.save(str(output_path))

# ORIGINAL STAYS SAFE!
```

**Modify when:**
- Need to update different element types
- Want to add image insertion
- Need table data mapping

---

## Mapping Directory (`mappings/`)

### `mappings/ppt_mapping.json` - CONFIGURATION FILE
**Purpose:** Define Excel-to-PPT mappings
**Format:** JSON
**Most Important:** This file controls everything!

**Structure:**
```json
{
  "metadata": {
    "excel_file": "data/...",      // Where Excel is
    "template_file": "templates/...", // Where template is
    "output_file": "output/..."    // Where output goes
  },
  "mappings": [
    {
      "id": "unique_name",
      "slide_index": 0,             // 0-based slide number
      "elements": [
        {
          "type": "text",
          "placeholder_index": 0,   // 0-based text box number
          "excel_sheet": "Sheet1",  // Excel sheet name
          "excel_cell": "A1"        // Excel cell reference
        }
      ]
    }
  ]
}
```

**Why it exists:**
- All mappings in one place
- No code hardcoding
- Easy to change, understand, version control
- Can create multiple mapping files for different scenarios

**How to configure:**
1. Run `python inspect_template.py`
2. Note slide indices (0, 1, 2...)
3. Note placeholder indices on each slide (0, 1, 2...)
4. Determine which Excel cells have your data
5. Fill in mapping JSON

**Example:**
```json
{
  "id": "title_slide",
  "slide_index": 0,
  "elements": [
    {
      "placeholder_index": 0,
      "excel_sheet": "Sheet1",
      "excel_cell": "A1"  // Title from A1
    }
  ]
}
```

**Modify when:**
- Changing which cells map to PPT
- Adding new slides to template
- Changing Excel data structure
- Adding/removing placeholders

---

## Data Directory (`data/`)

### `data/App_ppt_macro_config.xlsm` - YOUR DATA FILE
**Purpose:** Contains the data to insert into PPT
**Format:** Excel (.xlsm with macros)
**You own this:** Your data, your updates

**Structure:**
```
Sheet1:
A1 → Text that goes to Slide 0, Placeholder 0
B1 → Text that goes to Slide 0, Placeholder 1
A2 → Text that goes to Slide 1, Placeholder 0
... etc
```

**How to use:**
1. Update cells based on your mapping
2. Run `python main.py`
3. System reads your data
4. PPT auto-updates

**Modify when:**
- You have new data
- You want to update presentation
- You change what slides display

---

## Templates Directory (`templates/`)

### `templates/App_Final_Sample_Deck 6.pptx` - YOUR TEMPLATE
**Purpose:** Master presentation template
**Format:** PowerPoint (.pptx)
**Critical:** SYSTEM NEVER MODIFIES THIS

**What's in it:**
- Slide layouts
- Formatting and design
- Colors, fonts, styles
- Placeholder text boxes (to be filled)

**How it's protected:**
```
Read-Only Loading
    ↓
Complete Copy in Memory
    ↓
Copy is Modified
    ↓
Copy is Saved to Output
    ↓
Original Template = UNCHANGED
```

**Modify when:**
- Changing slide design
- Adding new slides
- Changing colors/formatting
- Adding new text boxes

**Important:** Make changes in PowerPoint, not in system. System reads template as-is.

---

## Output Directory (`output/`)

### `output/generated_ppt.pptx` - THE RESULT
**Purpose:** Your generated presentation
**Generated:** Every time you run `python main.py`
**This is:** What you download and distribute

**Lifecycle:**
1. Run `python main.py`
2. System creates this file (overwriting previous)
3. Contains your latest data from Excel
4. Ready to download/share
5. You can delete it (will regenerate next run)

---

## Optional Files

### `app_server.py` - OPTIONAL WEB SERVER
**Purpose:** Serve PPT generation via HTTP
**Optional:** You don't need this
**Use when:** Want web interface or API

**Starts Web Server:**
```bash
python app_server.py
```

**Provides Endpoints:**
- `GET /` - Home page
- `GET /status` - System status
- `GET /config` - View mapping config
- `GET /generate` - Generate and download PPT

**Why optional:**
- Command-line `main.py` works fine
- Flask is extra dependency
- Only needed for web interface

---

### `inspect_template.py` - OPTIONAL INSPECTOR
**Purpose:** Analyze your PPT template
**Optional:** One-time setup tool
**Use for:** Understanding template structure

**Shows:**
- How many slides
- How many text boxes per slide
- Which box is which index
- Current text content

**Run it:**
```bash
python inspect_template.py
```

**Why helpful:**
- Determines correct placeholder indices
- Saves time configuring mapping
- Prevents index errors

---

## Directory Structure Summary

```
ppt_auto/                          ← Root folder
│
├── main.py                        ← ENTRY POINT (user runs this)
├── requirements.txt               ← Dependencies to install
│
├── README.md                      ← Full documentation
├── QUICKSTART.md                  ← Fast setup
├── SETUP_GUIDE.md                 ← Detailed setup
├── ARCHITECTURE.md                ← Technical design
├── EXAMPLES.md                    ← Real-world examples
│
├── data/                          ← INPUT
│   └── App_ppt_macro_config.xlsm  ← Your Excel data
│
├── templates/                     ← INPUT (read-only)
│   └── App_Final_Sample_Deck 6.pptx ← Your template (never modified)
│
├── output/                        ← OUTPUT
│   └── generated_ppt.pptx         ← Your result (generated per run)
│
├── mappings/                      ← CONFIGURATION
│   └── ppt_mapping.json           ← Excel→PPT mapping (THE CONFIGURATION)
│
├── services/                      ← COMPONENTS
│   ├── __init__.py
│   ├── excel_reader.py            ← Reads Excel
│   └── ppt_generator.py           ← Generates PPT safely
│
└── (optional files)
    ├── app_server.py              ← Optional web server
    └── inspect_template.py        ← Optional template inspector
```

---

## File Modification Guide

**Which files should YOU modify?**

| File | Modify? | When? | How? |
|------|---------|-------|------|
| `main.py` | ❌ No | - | - |
| `requirements.txt` | ❌ No | - | - |
| `*.md` | ✓ Yes | Typos/updates | Text editor |
| `data/App_ppt_macro_config.xlsm` | ✓ Yes | New data | Excel |
| `mappings/ppt_mapping.json` | ✓ Yes | Change mapping | Text editor |
| `templates/App_Final_Sample_Deck 6.pptx` | ✓ Yes | Change design | PowerPoint |
| `services/*.py` | ❌ No* | Advanced | Code editor |
| `app_server.py` | ✓ Maybe | Want web interface | Code editor |
| `inspect_template.py` | ❌ No | - | - |

*Only if you're extending functionality

---

## File Dependencies

```
User runs main.py
    ↓ loads
ppt_mapping.json
    ↓ reads
data/App_ppt_macro_config.xlsm
    ↓ uses ExcelReader
services/excel_reader.py
    ↓ reads
templates/App_Final_Sample_Deck 6.pptx
    ↓ uses PPTGenerator
services/ppt_generator.py
    ↓ creates
output/generated_ppt.pptx
    ↓ ready for
User to download
```

---

## Summary: The 5 Key Files

If you only understand 5 files, understand these:

1. **`ppt_mapping.json`** - The configuration (YOU keep this in sync with your needs)
2. **`data/App_ppt_macro_config.xlsm`** - Your input data (YOU update this regularly)
3. **`templates/App_Final_Sample_Deck 6.pptx`** - Your template (YOU design in PowerPoint)
4. **`main.py`** - The runner (YOU execute this - `python main.py`)
5. **`output/generated_ppt.pptx`** - Your result (YOU download this)

Everything else supports these 5.

---

## File Checklist

Before you start:

- [ ] `requirements.txt` - List of packages
- [ ] `main.py` - Entry point script
- [ ] `services/excel_reader.py` - Excel reading
- [ ] `services/ppt_generator.py` - PPT generation
- [ ] `services/__init__.py` - Package init
- [ ] `mappings/ppt_mapping.json` - Configuration
- [ ] `data/App_ppt_macro_config.xlsm` - Excel file
- [ ] `templates/App_Final_Sample_Deck 6.pptx` - Template
- [ ] `output/` - Empty output folder
- [ ] README.md - Documentation

All files present? Run: `python main.py`

---

Congratulations! You now understand every file in the system!

