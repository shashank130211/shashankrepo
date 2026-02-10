"""
Excel Reader Service
"""
import openpyxl
from pathlib import Path
from typing import Any, List, Dict, Optional
import logging

logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)

class ExcelReader:
    def __init__(self, excel_file_path: str):
        self.excel_path = Path(excel_file_path)
        if not self.excel_path.exists():
            raise FileNotFoundError(f"Excel file not found: {excel_file_path}")
        
        logger.info(f"Loading Excel file: {self.excel_path.name}...")
        # data_only=True ensures we get the calculated values, not formulas
        self.workbook = openpyxl.load_workbook(self.excel_path, data_only=True)

    def get_master_instructions(self) -> List[Dict]:
        """
        Reads the 'Master_sheet' configuration.
        Only call this on the Config Excel file.
        """
        try:
            ws = self.workbook["Master_sheet"]
            instructions = []
            
            # Iterate from row 2
            for row in ws.iter_rows(min_row=2, values_only=True):
                # Columns: A=SheetName, B=SlideNumber, C=Element, D=Range
                if not row[0]: 
                    continue
                
                instruction = {
                    "source_sheet": str(row[0]).strip(),
                    "slide_number": int(row[1]),
                    "element_name": str(row[2]).strip(),
                    "data_range": str(row[3]).strip()
                }
                instructions.append(instruction)
            
            return instructions
        except KeyError:
            logger.error("Master_sheet not found! Are you reading the Config file?")
            raise

    def get_range_data(self, sheet_name: str, cell_range: str) -> List[List[Any]]:
        """
        Reads data from the Data Excel file.
        """
        try:
            if sheet_name not in self.workbook.sheetnames:
                logger.warning(f"Sheet '{sheet_name}' not found in {self.excel_path.name}")
                return []

            ws = self.workbook[sheet_name]
            data = []
            
            # Handle standard range like "A1:B4"
            if ":" in cell_range:
                rows = ws[cell_range]
                for row in rows:
                    # Convert tuple row to list
                    row_data = [cell.value if cell.value is not None else "" for cell in row]
                    data.append(row_data)
            else:
                # Handle single cell "A1"
                cell = ws[cell_range]
                data.append([cell.value if cell.value is not None else ""])

            return data
        except Exception as e:
            logger.error(f"Error reading {sheet_name} range {cell_range}: {e}")
            return []

    def close(self):
        self.workbook.close()

    def __enter__(self):
        return self

    def __exit__(self, exc_type, exc_val, exc_tb):
        self.close()