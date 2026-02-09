"""
Excel Reader Service
Dynamically reads data from Excel files without hardcoding cell references.
Handles sheets, cells, and ranges flexibly.
"""

import pandas as pd
import openpyxl
from pathlib import Path
from typing import Any, Dict, List, Optional
import logging

# Setup logging
logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)


class ExcelReader:
    """
    Service to read data from Excel files dynamically.
    Supports both .xlsx (openpyxl) and .xlsm (macro-enabled) formats.
    """

    def __init__(self, excel_file_path: str):
        """
        Initialize Excel reader.

        Args:
            excel_file_path: Path to the Excel file
        """
        self.excel_path = Path(excel_file_path)

        if not self.excel_path.exists():
            raise FileNotFoundError(f"Excel file not found: {excel_file_path}")

        logger.info(f"Initializing Excel reader for: {self.excel_path}")

        # Load workbook
        try:
            self.workbook = openpyxl.load_workbook(self.excel_path, data_only=True)
            self.excel_file = self.excel_path
            logger.info(f"Successfully loaded workbook: {self.excel_path}")
        except Exception as e:
            logger.error(f"Failed to load workbook: {e}")
            raise

    def get_sheet_names(self) -> List[str]:
        """Get all sheet names from the workbook."""
        return self.workbook.sheetnames

    def get_cell_value(self, sheet_name: str, cell_reference: str) -> Any:
        """
        Get value from a specific cell.

        Args:
            sheet_name: Name of the worksheet (e.g., 'Sheet1')
            cell_reference: Cell reference in Excel format (e.g., 'A1', 'B5')

        Returns:
            Cell value
        """
        try:
            sheet = self.workbook[sheet_name]
            cell = sheet[cell_reference]
            value = cell.value

            # Handle None values
            if value is None:
                logger.warning(
                    f"Cell {cell_reference} in sheet '{sheet_name}' is empty"
                )
                return ""

            logger.debug(f"Retrieved {cell_reference}: {value}")
            return value
        except KeyError as e:
            logger.error(f"Sheet '{sheet_name}' not found. Available sheets: {self.get_sheet_names()}")
            raise ValueError(f"Sheet not found: {sheet_name}") from e
        except Exception as e:
            logger.error(f"Error reading cell {cell_reference}: {e}")
            raise

    def get_range_values(
        self, sheet_name: str, start_cell: str, end_cell: str
    ) -> List[List[Any]]:
        """
        Get values from a range of cells.

        Args:
            sheet_name: Name of the worksheet
            start_cell: Starting cell (e.g., 'A1')
            end_cell: Ending cell (e.g., 'C10')

        Returns:
            2D list of values
        """
        try:
            sheet = self.workbook[sheet_name]
            range_values = []

            for row in sheet[f"{start_cell}:{end_cell}"]:
                row_values = [cell.value if cell.value is not None else "" for cell in row]
                range_values.append(row_values)

            logger.info(f"Retrieved range {start_cell}:{end_cell} from '{sheet_name}'")
            return range_values
        except Exception as e:
            logger.error(f"Error reading range {start_cell}:{end_cell}: {e}")
            raise

    def get_table_data(
        self, sheet_name: str, has_header: bool = True
    ) -> pd.DataFrame:
        """
        Get entire sheet as a DataFrame.

        Args:
            sheet_name: Name of the worksheet
            has_header: Whether first row is header

        Returns:
            Pandas DataFrame
        """
        try:
            df = pd.read_excel(self.excel_path, sheet_name=sheet_name)
            logger.info(f"Retrieved table from '{sheet_name}': {df.shape[0]} rows, {df.shape[1]} columns")
            return df
        except Exception as e:
            logger.error(f"Error reading table from '{sheet_name}': {e}")
            raise

    def get_column_values(self, sheet_name: str, column: str) -> List[Any]:
        """
        Get all values from a column.

        Args:
            sheet_name: Name of the worksheet
            column: Column letter (e.g., 'A', 'B')

        Returns:
            List of values
        """
        try:
            sheet = self.workbook[sheet_name]
            column_values = []

            for row in sheet.iter_rows(min_col=openpyxl.utils.get_column_letter(ord(column) - ord('A') + 1), max_col=openpyxl.utils.get_column_letter(ord(column) - ord('A') + 1)):
                for cell in row:
                    if cell.value is not None:
                        column_values.append(cell.value)

            logger.info(f"Retrieved column {column} from '{sheet_name}': {len(column_values)} values")
            return column_values
        except Exception as e:
            logger.error(f"Error reading column {column}: {e}")
            raise

    def get_row_values(self, sheet_name: str, row_num: int) -> List[Any]:
        """
        Get all values from a row.

        Args:
            sheet_name: Name of the worksheet
            row_num: Row number (1-based)

        Returns:
            List of values
        """
        try:
            sheet = self.workbook[sheet_name]
            row_values = []

            for cell in sheet[row_num]:
                if cell.value is not None:
                    row_values.append(cell.value)

            logger.info(f"Retrieved row {row_num} from '{sheet_name}': {len(row_values)} values")
            return row_values
        except Exception as e:
            logger.error(f"Error reading row {row_num}: {e}")
            raise

    def validate_sheet_and_cell(self, sheet_name: str, cell_reference: str) -> bool:
        """
        Validate that sheet and cell exist.

        Args:
            sheet_name: Name of the worksheet
            cell_reference: Cell reference

        Returns:
            True if valid
        """
        try:
            if sheet_name not in self.get_sheet_names():
                logger.error(f"Sheet '{sheet_name}' not found")
                return False

            sheet = self.workbook[sheet_name]
            _ = sheet[cell_reference]
            return True
        except Exception as e:
            logger.error(f"Validation failed for {sheet_name}.{cell_reference}: {e}")
            return False

    def close(self):
        """Close the workbook."""
        self.workbook.close()
        logger.info("Workbook closed")

    def __enter__(self):
        """Context manager entry."""
        return self

    def __exit__(self, exc_type, exc_val, exc_tb):
        """Context manager exit."""
        self.close()


def read_excel_for_mapping(excel_path: str, mapping: Dict) -> Dict[str, Any]:
    """
    Helper function to read Excel data based on mapping configuration.

    Args:
        excel_path: Path to Excel file
        mapping: Mapping configuration dictionary

    Returns:
        Dictionary with extracted values
    """
    extracted_data = {}

    with ExcelReader(excel_path) as reader:
        # Process each mapping entry
        for map_entry in mapping.get("mappings", []):
            slide_id = map_entry.get("id")
            extracted_data[slide_id] = {}

            for element in map_entry.get("elements", []):
                sheet_name = element.get("excel_sheet")
                cell_ref = element.get("excel_cell")
                placeholder_idx = element.get("placeholder_index")

                try:
                    value = reader.get_cell_value(sheet_name, cell_ref)
                    extracted_data[slide_id][placeholder_idx] = value
                    logger.info(f"Mapped {sheet_name}.{cell_ref} → Slide {slide_id}, Placeholder {placeholder_idx}")
                except Exception as e:
                    logger.warning(f"Could not read {sheet_name}.{cell_ref}: {e}")
                    extracted_data[slide_id][placeholder_idx] = ""

    return extracted_data


if __name__ == "__main__":
    # Example usage
    excel_file = "data/App_ppt_macro_config.xlsm"

    try:
        with ExcelReader(excel_file) as reader:
            print("Available sheets:", reader.get_sheet_names())
            print("\nSample data from A1:", reader.get_cell_value("Sheet1", "A1"))
    except Exception as e:
        print(f"Error: {e}")
