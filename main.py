import logging
from services.excel_reader import ExcelReader
from services.ppt_generator import PPTGenerator

# ==========================================
# FILE CONFIGURATION
# ==========================================
CONFIG_FILE = "data/App_ppt_macro_config.xlsm"       # The file with Master_sheet -> for mapping instructions
DATA_FILE   = "data/com.mcdonalds.mobile app.xlsm"   ## change the name here with the actual mcdonalds data file -> this file has the actual data to be read and updated in PPT
TEMPLATE    = "templates/App_Final_Sample_Deck 6.pptx"
OUTPUT      = "output/generated_ppt.pptx"
# ==========================================

logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)

def main():
    logger.info("Starting Automation Pipeline...")

    # 1. Load the Configuration (Master_sheet)
    try:
        with ExcelReader(CONFIG_FILE) as config_reader:
            instructions = config_reader.get_master_instructions()
            logger.info(f"✓ Loaded {len(instructions)} instructions from {CONFIG_FILE}")
    except Exception as e:
        logger.error(f"Failed to load config file: {e}")
        return

    # 2. Load the Actual Data File & PPT Template
    try:
        data_reader = ExcelReader(DATA_FILE) # We keep this open during the loop
        ppt_gen = PPTGenerator(TEMPLATE, OUTPUT)
        ppt_gen.create_working_copy()
        logger.info(f"✓ Data file and Template loaded successfully")
    except Exception as e:
        logger.error(f"Failed to initialize resources: {e}")
        return

    # 3. Execute Instructions
    logger.info("-" * 50)
    for inst in instructions:
        # Extract instruction details
        sheet_name = inst['source_sheet']   # e.g., "5_1(table)"
        slide_num  = inst['slide_number']   # e.g., 5
        element    = inst['element_name']   # e.g., "Table1"
        data_range = inst['data_range']     # e.g., "A1:B4"
        
        # Convert Excel slide number (1-based) to Python index (0-based)
        slide_idx = slide_num - 1

        # Step A: Get Data from DATA FILE
        # Note: We use data_reader here, NOT config_reader
        data = data_reader.get_range_data(sheet_name, data_range)
        
        if not data:
            logger.warning(f"No data found for {sheet_name} ({data_range})")
            continue

        # Step B: Update PPT
        if "table" in element.lower():
            # Extract number from "Table1" -> 0
            try:
                # Simple logic to find the N-th table
                # If element is "Table1", index is 0. "Table2" is 1.
                idx_char = ''.join(filter(str.isdigit, element))
                tbl_idx = int(idx_char) - 1 if idx_char else 0
            except:
                tbl_idx = 0
            
            ppt_gen.update_table(slide_idx, tbl_idx, data)

        elif "chart" in element.lower():
            try:
                idx_char = ''.join(filter(str.isdigit, element))
                chart_idx = int(idx_char) - 1 if idx_char else 0
            except:
                chart_idx = 0
                
            ppt_gen.update_chart(slide_idx, chart_idx, data)
        
        else:
            # Assume it's a text box? (Optional logic)
            pass

    # 4. Cleanup and Save
    data_reader.close()
    ppt_gen.save()
    logger.info("-" * 50)
    logger.info(f"SUCCESS! Presentation saved to: {OUTPUT}")

if __name__ == "__main__":
    main()