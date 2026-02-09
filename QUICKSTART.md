# QUICKSTART - Get Started in 2 Minutes

**TL;DR:** Install → Configure → Run. That's it!

---

## Step 1: Install (30 seconds)

```bash
cd c:\Users\YourName\Desktop\ppt_auto
pip install -r requirements.txt
```

✓ Done!

---

## Step 2: Move Files (30 seconds)

```bash
# Copy Excel to data folder
Copy-Item "App_ppt_macro_config.xlsm" -Destination "data/"

# Copy template to templates folder  
Copy-Item "App_Final_Sample_Deck 6.pptx" -Destination "templates/"
```

✓ Done!

---

## Step 3: Configure (30 seconds)

Open `mappings/ppt_mapping.json` and update:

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

**Don't know placeholder indices?** Run:
```bash
python inspect_template.py
```

This shows you all text boxes on each slide.

✓ Done!

---

## Step 4: Test (10 seconds)

```bash
python main.py
```

**Expected:**
```
✓ AUTOMATION COMPLETED SUCCESSFULLY
📄 Download your PPT: C:\...\output\generated_ppt.pptx
```

---

## Step 5: Use (forever)

**To generate new PPT:**

1. Update Excel file
2. Run `python main.py`
3. Download PPT from `output/`

**That's it. Repeat anytime.**

---

## Complete Project Structure

After setup, your folder should look like:

```
ppt_auto/
├── data/
│   └── App_ppt_macro_config.xlsm    ✓
├── templates/
│   └── App_Final_Sample_Deck 6.pptx ✓
├── output/
│   └── generated_ppt.pptx           (generated)
├── mappings/
│   └── ppt_mapping.json             ✓
├── services/
│   ├── excel_reader.py              ✓
│   ├── ppt_generator.py             ✓
│   └── __init__.py                  ✓
├── main.py                          ✓
└── requirements.txt                 ✓
```

---

## Troubleshooting (1 minute)

### "Module not found"
```bash
pip install -r requirements.txt
```

### "Excel file not found"
Move `App_ppt_macro_config.xlsm` to `data/` folder

### "Template not found"
Move `App_Final_Sample_Deck 6.pptx` to `templates/` folder

### "Placeholder index out of range"
```bash
python inspect_template.py  # See correct indices
# Update ppt_mapping.json
python main.py              # Try again
```

---

## Optional: Web Server

Want to download PPT from browser?

```bash
pip install flask
python app_server.py
```

Visit: `http://localhost:5000/generate`

---

## Working? ✓

Your system works if:
- ✓ `python main.py` runs without errors
- ✓ Output PPT has data from Excel
- ✓ Template file unchanged
- ✓ Takes < 1 second

---

## Next Steps

- Read [README.md](README.md) for full documentation
- See [EXAMPLES.md](EXAMPLES.md) for real-world scenarios
- Review [SETUP_GUIDE.md](SETUP_GUIDE.md) for detailed walkthrough
- Check [ARCHITECTURE.md](ARCHITECTURE.md) to understand how it works

---

## Daily Usage

```bash
# 1. Edit Excel data
notepad data\App_ppt_macro_config.xlsm

# 2. Generate PPT
python main.py

# 3. Get PPT (one-liner)
cd output && start generated_ppt.pptx
```

**Done! Enjoy automated PPT generation!**

