# EXAMPLES - Real-World Usage Scenarios

This document provides practical examples for different use cases and configurations.

---

## Example 1: Simple Title + Subtitle Presentation

### Scenario
- 2-slide presentation
- Slide 1: Just title and subtitle
- Slide 2: Just a content block

### Excel File Structure
```
File: data/sample.xlsx

Sheet1:
┌─────────────────────────────────────┐
│ A          │ B                       │
├─────────────────────────────────────┤
│ Annual     │ Q1 Financial Review     │
│ Report     │                         │
│ 2026       │                         │
│            │ Prepared by: Finance    │
│            │ Date: Feb 9, 2026       │
└─────────────────────────────────────┘
```

### PPT Template Structure
```
Slide 0 (Title Slide):
  [0] Title text box: "Click to edit..."
  [1] Subtitle text box: "Click to edit..."

Slide 1 (Content Slide):
  [0] Title text box: "Click to edit..."
  [1] Body text box: "Click to edit..."
```

### Mapping Configuration
```json
{
  "metadata": {
    "excel_file": "data/sample.xlsx",
    "template_file": "templates/template.pptx",
    "output_file": "output/report.pptx"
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
          "description": "Main title"
        },
        {
          "type": "text",
          "placeholder_index": 1,
          "excel_sheet": "Sheet1",
          "excel_cell": "B1",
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
          "excel_cell": "B3",
          "description": "Content title"
        },
        {
          "type": "text",
          "placeholder_index": 1,
          "excel_sheet": "Sheet1",
          "excel_cell": "B4",
          "description": "Content body"
        }
      ]
    }
  ]
}
```

### Usage
```bash
# Update Excel data
# Open data/sample.xlsx, modify cells A1, B1, B3, B4
# Save file

# Generate PPT
python main.py

# Result: output/report.pptx with new data
```

---

## Example 2: Multi-Slide Report with Dynamic Content

### Scenario
Corporate quarterly report with:
- Cover slide
- Executive summary
- Key metrics
- Appendix

### Excel Structure
```
data/quarterly_report.xlsx

Sheet1:
┌──────┬─────────────────────────┐
│ Cell │ Content                 │
├──────┼─────────────────────────┤
│ A1   │ Q1 2026 Financial Report│
│ A2   │ Finance Department      │
│ A3   │ Executive Summary       │
│ A4   │ Strong growth in Q1...  │
│ A5   │ Key Metrics             │
│ A6   │ Revenue: $2.5M          │
│ A7   │ Growth Rate: 15%        │
│ A8   │ Conclusion              │
│ A9   │ Overall strong quarter  │
└──────┴─────────────────────────┘
```

### Mapping Configuration
```json
{
  "metadata": {
    "excel_file": "data/quarterly_report.xlsx",
    "template_file": "templates/corporate_template.pptx",
    "output_file": "output/Q1_2026_Report.pptx"
  },
  "mappings": [
    {
      "id": "cover_slide",
      "slide_index": 0,
      "elements": [
        {
          "type": "text",
          "placeholder_index": 0,
          "excel_sheet": "Sheet1",
          "excel_cell": "A1"
        },
        {
          "type": "text",
          "placeholder_index": 1,
          "excel_sheet": "Sheet1",
          "excel_cell": "A2"
        }
      ]
    },
    {
      "id": "summary_slide",
      "slide_index": 1,
      "elements": [
        {
          "type": "text",
          "placeholder_index": 0,
          "excel_sheet": "Sheet1",
          "excel_cell": "A3"
        },
        {
          "type": "text",
          "placeholder_index": 1,
          "excel_sheet": "Sheet1",
          "excel_cell": "A4"
        }
      ]
    },
    {
      "id": "metrics_slide",
      "slide_index": 2,
      "elements": [
        {
          "type": "text",
          "placeholder_index": 0,
          "excel_sheet": "Sheet1",
          "excel_cell": "A5"
        },
        {
          "type": "text",
          "placeholder_index": 1,
          "excel_sheet": "Sheet1",
          "excel_cell": "A6"
        },
        {
          "type": "text",
          "placeholder_index": 2,
          "excel_sheet": "Sheet1",
          "excel_cell": "A7"
        }
      ]
    },
    {
      "id": "conclusion_slide",
      "slide_index": 3,
      "elements": [
        {
          "type": "text",
          "placeholder_index": 0,
          "excel_sheet": "Sheet1",
          "excel_cell": "A8"
        },
        {
          "type": "text",
          "placeholder_index": 1,
          "excel_sheet": "Sheet1",
          "excel_cell": "A9"
        }
      ]
    }
  ]
}
```

### Monthly Updates
```bash
# Every month:
# 1. Update Excel with new data
data/quarterly_report.xlsx:
  - A1: "Q2 2026 Financial Report"
  - A4: "Continued momentum in Q2..."
  - A6: "Revenue: $2.8M"
  - A7: "Growth Rate: 18%"
  - A9: "Outstanding quarter"

# 2. Generate new PPT
python main.py

# 3. New report ready in output/Q1_2026_Report.pptx
```

---

## Example 3: Multiple Sheets Source Data

### Scenario
Dashboard presentation pulling from multiple Excel sheets:
- Overview sheet → Executive summary slide
- Metrics sheet → Metrics slide
- Analysis sheet → Detailed analysis slide

### Excel Structure
```
File: data/dashboard.xlsx

Sheet: "Overview"
┌─────┬──────────────────┐
│ A1  │ Monthly Dashboard│
│ A2  │ February 2026    │
└─────┴──────────────────┘

Sheet: "Metrics"
┌─────┬──────────────────┐
│ A1  │ Revenue          │
│ B1  │ $2.5M            │
│ A2  │ Expenses         │
│ B2  │ $1.8M            │
└─────┴──────────────────┘

Sheet: "Analysis"
┌─────┬──────────────────┐
│ A1  │ Key Insights     │
│ A2  │ Sales trending up│
│ A3  │ Costs controlled │
└─────┴──────────────────┘
```

### Mapping Configuration
```json
{
  "metadata": {
    "excel_file": "data/dashboard.xlsx",
    "template_file": "templates/dashboard_template.pptx",
    "output_file": "output/monthly_dashboard.pptx"
  },
  "mappings": [
    {
      "id": "cover_slide",
      "slide_index": 0,
      "elements": [
        {
          "type": "text",
          "placeholder_index": 0,
          "excel_sheet": "Overview",
          "excel_cell": "A1"
        },
        {
          "type": "text",
          "placeholder_index": 1,
          "excel_sheet": "Overview",
          "excel_cell": "A2"
        }
      ]
    },
    {
      "id": "metrics_slide",
      "slide_index": 1,
      "elements": [
        {
          "type": "text",
          "placeholder_index": 0,
          "excel_sheet": "Metrics",
          "excel_cell": "A1"
        },
        {
          "type": "text",
          "placeholder_index": 1,
          "excel_sheet": "Metrics",
          "excel_cell": "B1"
        },
        {
          "type": "text",
          "placeholder_index": 2,
          "excel_sheet": "Metrics",
          "excel_cell": "A2"
        },
        {
          "type": "text",
          "placeholder_index": 3,
          "excel_sheet": "Metrics",
          "excel_cell": "B2"
        }
      ]
    },
    {
      "id": "analysis_slide",
      "slide_index": 2,
      "elements": [
        {
          "type": "text",
          "placeholder_index": 0,
          "excel_sheet": "Analysis",
          "excel_cell": "A1"
        },
        {
          "type": "text",
          "placeholder_index": 1,
          "excel_sheet": "Analysis",
          "excel_cell": "A2"
        },
        {
          "type": "text",
          "placeholder_index": 2,
          "excel_sheet": "Analysis",
          "excel_cell": "A3"
        }
      ]
    }
  ]
}
```

### Daily/Weekly Updates
```bash
# Update relevant sheets with new data
# Sheets auto-update from upstream systems

# Generate dashboard
python main.py

# New dashboard ready instantly
```

---

## Example 4: Education - Course Materials

### Scenario
Lecturer creates weekly course material presentations with student data from a roster.

### Excel Structure
```
data/course_roster.xlsx

Sheet: "Week1"
┌──────────┬──────────────────┐
│ A        │ B                │
├──────────┼──────────────────┤
│ Week     │ 1                │
│ Topic    │ Introduction     │
│ Slides   │ 5                │
│ Readings │ Chapters 1-3    │
│ Homework │ Exercise Set 1   │
│ Date     │ Feb 10, 2026     │
└──────────┴──────────────────┘
```

### Mapping Configuration
```json
{
  "metadata": {
    "excel_file": "data/course_roster.xlsx",
    "template_file": "templates/lecture_template.pptx",
    "output_file": "output/Week1_Lecture.pptx"
  },
  "mappings": [
    {
      "id": "title_slide",
      "slide_index": 0,
      "elements": [
        {
          "type": "text",
          "placeholder_index": 0,
          "excel_sheet": "Week1",
          "excel_cell": "B1"
        },
        {
          "type": "text",
          "placeholder_index": 1,
          "excel_sheet": "Week1",
          "excel_cell": "B2"
        }
      ]
    },
    {
      "id": "overview_slide",
      "slide_index": 1,
      "elements": [
        {
          "type": "text",
          "placeholder_index": 0,
          "excel_sheet": "Week1",
          "excel_cell": "B3"
        },
        {
          "type": "text",
          "placeholder_index": 1,
          "excel_sheet": "Week1",
          "excel_cell": "B4"
        },
        {
          "type": "text",
          "placeholder_index": 2,
          "excel_sheet": "Week1",
          "excel_cell": "B5"
        }
      ]
    }
  ]
}
```

### Weekly Workflow
```bash
# 1. Update Excel with new week's content
data/course_roster.xlsx

# 2. Generate slides
python main.py

# 3. Distribute to students
cp output/Week1_Lecture.pptx ~/Dropbox/Class/

# 4. Next week, update Excel data and repeat
```

---

## Example 5: Sales Proposals - Template with Dynamic Data

### Scenario
Sales team uses standard proposal template but needs to customize with:
- Client name
- Project details
- Custom pricing

### Excel Structure
```
data/proposal_2026_001.xlsx

Sheet: "Client"
┌────────────┬─────────────────────┐
│ A          │ B                   │
├────────────┼─────────────────────┤
│ ClientName │ Acme Inc            │
│ Address    │ 123 Main St         │
│ Contact    │ John Smith          │
│ Title      │ Proposal: Web Dev   │
│ ProjectDesc│ Full-stack redesign │
│ Duration   │ 6 months            │
│ Price      │ $150,000            │
│ Deadline   │ April 15, 2026      │
└────────────┴─────────────────────┘
```

### Mapping Configuration
```json
{
  "metadata": {
    "excel_file": "data/proposal_2026_001.xlsx",
    "template_file": "templates/proposal_template.pptx",
    "output_file": "output/Acme_Inc_Proposal.pptx"
  },
  "mappings": [
    {
      "id": "title_slide",
      "slide_index": 0,
      "elements": [
        {
          "type": "text",
          "placeholder_index": 0,
          "excel_sheet": "Client",
          "excel_cell": "B4",
          "description": "Proposal title"
        },
        {
          "type": "text",
          "placeholder_index": 1,
          "excel_sheet": "Client",
          "excel_cell": "B1",
          "description": "Client name"
        }
      ]
    },
    {
      "id": "overview_slide",
      "slide_index": 1,
      "elements": [
        {
          "type": "text",
          "placeholder_index": 0,
          "excel_sheet": "Client",
          "excel_cell": "B5",
          "description": "Project description"
        },
        {
          "type": "text",
          "placeholder_index": 1,
          "excel_sheet": "Client",
          "excel_cell": "B6",
          "description": "Duration"
        }
      ]
    },
    {
      "id": "details_slide",
      "slide_index": 2,
      "elements": [
        {
          "type": "text",
          "placeholder_index": 0,
          "excel_sheet": "Client",
          "excel_cell": "B2",
          "description": "Client address"
        },
        {
          "type": "text",
          "placeholder_index": 1,
          "excel_sheet": "Client",
          "excel_cell": "B3",
          "description": "Contact person"
        }
      ]
    },
    {
      "id": "pricing_slide",
      "slide_index": 3,
      "elements": [
        {
          "type": "text",
          "placeholder_index": 0,
          "excel_sheet": "Client",
          "excel_cell": "B7",
          "description": "Total price"
        },
        {
          "type": "text",
          "placeholder_index": 1,
          "excel_sheet": "Client",
          "excel_cell": "B8",
          "description": "Proposal deadline"
        }
      ]
    }
  ]
}
```

### Sales Workflow
```bash
# Sales creates new Excel file per client/proposal
# data/proposal_2026_001.xlsx (Acme Inc)
# data/proposal_2026_002.xlsx (TechCorp)
# data/proposal_2026_003.xlsx (Global Ltd)

# For each one:
python main.py  # Uses data/proposal.xlsx

# Outputs customized proposal
# output/Acme_Inc_Proposal.pptx - ready to send!

# Change mapping to point to different Excel file for different client
# Or use multiple mapping files
```

---

## Example 6: Custom Mapping for Different Scenarios

### Scenario
Same template, different data sources for different use cases.

### Setup
```
mappings/
├── ppt_mapping_simple.json        (Basic version)
├── ppt_mapping_detailed.json      (More placeholders)
└── ppt_mapping_minimal.json       (Fewest placeholders)

data/
├── simple_data.xlsx
├── detailed_data.xlsx
└── minimal_data.xlsx
```

### Usage
```bash
# For simple version
python -c "
from main import PPTAutoGenerator
engine = PPTAutoGenerator(config_path='mappings/ppt_mapping_simple.json')
engine.run()
"

# For detailed version
python -c "
from main import PPTAutoGenerator
engine = PPTAutoGenerator(config_path='mappings/ppt_mapping_detailed.json')
engine.run()
"
```

---

## Example 7: Automated Daily Report

### Setup Script (`generate_daily_report.py`)
```python
import os
from datetime import datetime
from main import PPTAutoGenerator

def generate_daily_report():
    """Generate daily report automatically."""
    
    # Generate PPT
    engine = PPTAutoGenerator(config_path="mappings/ppt_mapping.json")
    success = engine.run()
    
    if success:
        output_file = engine.get_output_file()
        
        # Archive with date
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        archive_name = f"reports/daily_report_{timestamp}.pptx"
        os.makedirs("reports", exist_ok=True)
        
        import shutil
        shutil.copy(output_file, archive_name)
        
        print(f"Report generated: {archive_name}")
        return True
    
    return False

if __name__ == "__main__":
    generate_daily_report()
```

### Windows Scheduled Task
```powershell
# Run daily at 8:00 AM
$action = New-ScheduledTaskAction `
    -Execute "python" `
    -Argument "C:\path\to\generate_daily_report.py"

$trigger = New-ScheduledTaskTrigger -Daily -At 08:00

Register-ScheduledTask `
    -Action $action `
    -Trigger $trigger `
    -TaskName "Daily_PPT_Report"
```

### Mac/Linux Cron
```bash
# Run daily at 8:00 AM
0 8 * * * cd /path/to/ppt_auto && python generate_daily_report.py
```

---

## Example 8: Error Handling & Recovery

### Scenario
Handle missing Excel data gracefully.

### Excel Structure
```
data/report.xlsx

Sheet1:
┌────┬──────────────────┐
│ A1 │ Report Title     │
│ A2 │ (EMPTY)          │ ← Missing data
│ A3 │ Some content     │
└────┴──────────────────┘
```

### Behavior
```
System reads:
  A1 → "Report Title"
  A2 → "" (empty, no error)
  A3 → "Some content"

PPT updates:
  Slide 0, placeholder 0 ← "Report Title"
  Slide 0, placeholder 1 ← "" (blank text box)
  Slide 1, placeholder 0 ← "Some content"

Result: Graceful handling, no crashes
```

### Verification
```python
from services.excel_reader import ExcelReader

with ExcelReader("data/report.xlsx") as reader:
    # Safe - returns empty string for empty cells
    empty_value = reader.get_cell_value("Sheet1", "A2")
    assert empty_value == ""
    print("✓ Empty cells handled safely")
```

---

## Checklist: Creating Your Own Example

To create a new automation workflow:

1. **Design Excel structure**
   - Decide which cells hold which data
   - Use consistent sheet names
   - Test with sample data

2. **Create/inspect PPT template**
   - Open template in PowerPoint
   - Note slide numbers (0-indexed)
   - Count text boxes on each slide (0-indexed)
   - Run `python inspect_template.py`

3. **Create mapping file**
   ```json
   {
     "metadata": { ... },
     "mappings": [
       {
         "id": "unique_id",
         "slide_index": X,
         "elements": [
           {
             "placeholder_index": Y,
             "excel_sheet": "SheetName",
             "excel_cell": "CellRef"
           }
         ]
       }
     ]
   }
   ```

4. **Test**
   ```bash
   python main.py
   ```

5. **Verify**
   - Check output PPT
   - Verify template unchanged
   - Test with updated Excel data

---

## Quick Reference: Cell References

| Notation | Example | Meaning |
|----------|---------|---------|
| Single cell | A1 | First cell in column A |
| Single cell | Z99 | Cell in column Z, row 99 |
| Large cell | AA100 | Double-letter column |
| Range | A1:C10 | For range operations |

All standard Excel notation supported.

---

## Success Criteria

Your automation is working correctly if:

✓ Excel updates → PPT updates automatically
✓ Template file unchanged after generation
✓ No code changes needed for data updates
✓ System runs in < 1 second
✓ Output always in output/ folder
✓ No errors in logs

If all above are true, you're all set!

---

## Next Steps

1. Start with Example 1 (simple setup)
2. Adapt the structure to your needs
3. Refer back to these examples as needed
4. Scale up to more complex scenarios

Happy automating!

