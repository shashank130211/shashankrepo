"""
Main Orchestration Script
Coordinates Excel reading, PPT generation, and file serving.
This is the entry point for the automation system.
"""

import json
import logging
import sys
from pathlib import Path
from typing import Dict, Any
from datetime import datetime

from services.excel_reader import ExcelReader, read_excel_for_mapping
from services.ppt_generator import PPTGenerator

# Setup logging
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(name)s - %(levelname)s - %(message)s'
)
logger = logging.getLogger(__name__)


class PPTAutoGenerator:
    """
    Main automation engine that coordinates the entire Excel-to-PPT pipeline.
    """

    def __init__(self, config_path: str = "mappings/ppt_mapping.json"):
        """
        Initialize the automation engine.

        Args:
            config_path: Path to the mapping configuration file
        """
        self.config_path = Path(config_path)
        self.mapping = None
        self.excel_reader = None
        self.ppt_generator = None

        logger.info("=" * 80)
        logger.info("POWERPOINT AUTOMATION ENGINE INITIALIZED")
        logger.info("=" * 80)

        # Load mapping configuration
        self.load_mapping()

    def load_mapping(self):
        """Load mapping configuration from JSON file."""
        try:
            with open(self.config_path, 'r') as f:
                self.mapping = json.load(f)
            logger.info(f"Mapping loaded from: {self.config_path}")
            logger.info(f"Configured mappings: {len(self.mapping.get('mappings', []))}")
        except FileNotFoundError:
            logger.error(f"Mapping file not found: {self.config_path}")
            raise
        except json.JSONDecodeError as e:
            logger.error(f"Invalid JSON in mapping file: {e}")
            raise

    def validate_files(self) -> bool:
        """
        Validate that all required files exist.

        Returns:
            True if all files are valid
        """
        excel_file = Path(self.mapping["metadata"]["excel_file"])
        template_file = Path(self.mapping["metadata"]["template_file"])

        files_valid = True

        if not excel_file.exists():
            logger.error(f"❌ Excel file not found: {excel_file}")
            files_valid = False
        else:
            logger.info(f"✓ Excel file found: {excel_file}")

        if not template_file.exists():
            logger.error(f"❌ Template file not found: {template_file}")
            files_valid = False
        else:
            logger.info(f"✓ Template file found: {template_file}")

        return files_valid

    def read_excel_data(self) -> Dict[str, Any]:
        """
        Read all data from Excel based on mapping.

        Returns:
            Dictionary with extracted Excel data
        """
        logger.info("-" * 80)
        logger.info("STEP 1: READING EXCEL DATA")
        logger.info("-" * 80)

        excel_file = self.mapping["metadata"]["excel_file"]

        try:
            extracted_data = read_excel_for_mapping(excel_file, self.mapping)
            logger.info(f"✓ Excel data extracted successfully")
            logger.info(f"  - Total mapped items: {len(extracted_data)}")
            for key, value in extracted_data.items():
                logger.info(f"  - {key}: {len(value)} placeholders")
            return extracted_data
        except Exception as e:
            logger.error(f"❌ Failed to read Excel data: {e}")
            raise

    def generate_presentation(self, excel_data: Dict[str, Any]) -> bool:
        """
        Generate PPT from template with Excel data.

        Args:
            excel_data: Data extracted from Excel

        Returns:
            True if successful
        """
        logger.info("-" * 80)
        logger.info("STEP 2: GENERATING PRESENTATION")
        logger.info("-" * 80)

        template_file = self.mapping["metadata"]["template_file"]
        output_file = self.mapping["metadata"]["output_file"]

        try:
            with PPTGenerator(template_file, output_file) as generator:
                success = generator.generate(excel_data, self.mapping)

                if success:
                    logger.info(f"✓ Presentation generated successfully")
                    logger.info(f"  - Template: {template_file} (UNCHANGED)")
                    logger.info(f"  - Output: {output_file}")
                    return True
                else:
                    logger.error("❌ PPT generation failed")
                    return False

        except Exception as e:
            logger.error(f"❌ Error generating presentation: {e}")
            return False

    def run(self) -> bool:
        """
        Execute the complete automation pipeline.

        Returns:
            True if successful
        """
        try:
            # Step 1: Validate files
            logger.info("-" * 80)
            logger.info("STEP 0: VALIDATING FILES")
            logger.info("-" * 80)

            if not self.validate_files():
                logger.error("❌ File validation failed")
                return False

            # Step 2: Read Excel
            excel_data = self.read_excel_data()

            # Step 3: Generate PPT
            success = self.generate_presentation(excel_data)

            if success:
                logger.info("=" * 80)
                logger.info("✓ AUTOMATION COMPLETED SUCCESSFULLY")
                logger.info("=" * 80)
                output_file = self.mapping["metadata"]["output_file"]
                logger.info(f"📄 Download your PPT: {Path(output_file).resolve()}")
                return True
            else:
                logger.error("=" * 80)
                logger.error("❌ AUTOMATION FAILED")
                logger.error("=" * 80)
                return False

        except Exception as e:
            logger.error(f"Critical error in automation pipeline: {e}")
            logger.error("=" * 80)
            return False

    def get_output_file(self) -> Path:
        """Return the path to the generated output file."""
        return Path(self.mapping["metadata"]["output_file"])


def main():
    """Main entry point."""
    try:
        # Initialize automation engine
        engine = PPTAutoGenerator(config_path="mappings/ppt_mapping.json")

        # Run the automation
        success = engine.run()

        # Print summary
        if success:
            output_file = engine.get_output_file()
            print("\n" + "=" * 80)
            print("SUCCESS!")
            print("=" * 80)
            print(f"Your PPT has been generated: {output_file.resolve()}")
            print("=" * 80)
            sys.exit(0)
        else:
            print("\n" + "=" * 80)
            print("FAILED!")
            print("Please check the logs above for details.")
            print("=" * 80)
            sys.exit(1)

    except Exception as e:
        logger.error(f"Fatal error: {e}")
        sys.exit(1)


if __name__ == "__main__":
    main()
