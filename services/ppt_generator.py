"""
PowerPoint Generator Service
Creates dynamic PPT files from a template without modifying the original template.
Updates placeholders and text boxes with data from Excel.
"""

import shutil
import logging
from pathlib import Path
from typing import Any, Dict, List, Optional
from copy import deepcopy

from pptx import Presentation
from pptx.util import Inches, Pt

logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)


class PPTGenerator:
    """
    Service to generate PowerPoint presentations from templates.
    Ensures the original template is never modified.
    """

    def __init__(self, template_path: str, output_path: str):
        """
        Initialize PPT generator.

        Args:
            template_path: Path to the template PPTX file (READ-ONLY)
            output_path: Path where generated PPT will be saved
        """
        self.template_path = Path(template_path)
        self.output_path = Path(output_path)

        # Validate template exists
        if not self.template_path.exists():
            raise FileNotFoundError(f"Template not found: {template_path}")

        logger.info(f"Template path: {self.template_path}")
        logger.info(f"Output path: {self.output_path}")

        # Create output directory if it doesn't exist
        self.output_path.parent.mkdir(parents=True, exist_ok=True)

        # Load template presentation (read-only, never modified)
        try:
            self.template_prs = Presentation(str(self.template_path))
            logger.info(f"Template loaded successfully: {len(self.template_prs.slides)} slides")
        except Exception as e:
            logger.error(f"Failed to load template: {e}")
            raise

        # Working presentation will be created from template
        self.working_prs = None

    def create_working_copy(self):
        """
        Create a working copy of the template for editing.
        The original template remains untouched.
        """
        try:
            # Create a temporary copy for working
            temp_path = self.output_path.parent / ".temp_presentation.pptx"
            shutil.copy2(self.template_path, temp_path)
            self.working_prs = Presentation(str(temp_path))
            logger.info("Working copy created from template")
            return self.working_prs
        except Exception as e:
            logger.error(f"Failed to create working copy: {e}")
            raise

    def update_slide_text(
        self, slide_index: int, placeholder_index: int, new_text: str
    ):
        """
        Update text in a specific placeholder on a slide.

        Args:
            slide_index: 0-based slide index
            placeholder_index: 0-based placeholder index on the slide
            new_text: New text to insert
        """
        if self.working_prs is None:
            raise RuntimeError("Working copy not created. Call create_working_copy() first.")

        try:
            if slide_index >= len(self.working_prs.slides):
                logger.warning(f"Slide index {slide_index} out of range")
                return False

            slide = self.working_prs.slides[slide_index]

            # Find text shapes
            text_shapes = [shape for shape in slide.shapes if hasattr(shape, "text_frame")]

            if placeholder_index >= len(text_shapes):
                logger.warning(
                    f"Placeholder index {placeholder_index} out of range on slide {slide_index}"
                )
                return False

            target_shape = text_shapes[placeholder_index]

            # Clear and update text
            text_frame = target_shape.text_frame
            text_frame.clear()
            p = text_frame.paragraphs[0]
            p.text = str(new_text)

            logger.info(
                f"Updated slide {slide_index}, placeholder {placeholder_index}: '{new_text[:50]}...'"
            )
            return True

        except Exception as e:
            logger.error(
                f"Error updating slide {slide_index}, placeholder {placeholder_index}: {e}"
            )
            return False

    def update_table_cell(
        self,
        slide_index: int,
        table_index: int,
        row: int,
        col: int,
        new_text: str,
    ):
        """
        Update text in a table cell.

        Args:
            slide_index: 0-based slide index
            table_index: 0-based table index on the slide
            row: Row index in the table
            col: Column index in the table
            new_text: New text
        """
        if self.working_prs is None:
            raise RuntimeError("Working copy not created. Call create_working_copy() first.")

        try:
            slide = self.working_prs.slides[slide_index]

            # Find tables
            tables = [shape for shape in slide.shapes if shape.has_table]

            if table_index >= len(tables):
                logger.warning(f"Table index {table_index} not found on slide {slide_index}")
                return False

            table = tables[table_index].table

            if row >= len(table.rows) or col >= len(table.columns):
                logger.warning(
                    f"Cell position ({row}, {col}) out of range in table {table_index}"
                )
                return False

            cell = table.cell(row, col)
            cell.text = str(new_text)

            logger.info(
                f"Updated table on slide {slide_index}, cell ({row}, {col}): '{new_text[:30]}...'"
            )
            return True

        except Exception as e:
            logger.error(f"Error updating table cell: {e}")
            return False

    def update_from_mapping(self, data: Dict[str, Dict[int, Any]], mapping: Dict):
        """
        Update presentation based on mapping configuration.

        Args:
            data: Extracted data from Excel reader
            mapping: Mapping configuration
        """
        if self.working_prs is None:
            raise RuntimeError("Working copy not created. Call create_working_copy() first.")

        try:
            for map_entry in mapping.get("mappings", []):
                slide_id = map_entry.get("id")
                slide_index = map_entry.get("slide_index")

                if slide_id not in data:
                    logger.warning(f"No data found for {slide_id}")
                    continue

                slide_data = data[slide_id]

                for element in map_entry.get("elements", []):
                    element_type = element.get("type", "text")
                    placeholder_idx = element.get("placeholder_index")

                    if placeholder_idx not in slide_data:
                        logger.warning(
                            f"No data for {slide_id} placeholder {placeholder_idx}"
                        )
                        continue

                    value = slide_data[placeholder_idx]

                    if element_type == "text":
                        self.update_slide_text(slide_index, placeholder_idx, value)
                    else:
                        logger.warning(f"Element type '{element_type}' not yet implemented")

            logger.info("Presentation updated successfully from mapping")

        except Exception as e:
            logger.error(f"Error updating presentation from mapping: {e}")
            raise

    def save(self):
        """
        Save the working presentation to output file.
        """
        if self.working_prs is None:
            raise RuntimeError("No presentation to save")

        try:
            self.working_prs.save(str(self.output_path))
            logger.info(f"Presentation saved: {self.output_path}")
            return True
        except Exception as e:
            logger.error(f"Failed to save presentation: {e}")
            return False

    def generate(self, data: Dict[str, Dict[int, Any]], mapping: Dict) -> bool:
        """
        Complete pipeline: create copy, update, and save.

        Args:
            data: Extracted data from Excel
            mapping: Mapping configuration

        Returns:
            True if successful
        """
        try:
            self.create_working_copy()
            self.update_from_mapping(data, mapping)
            self.save()
            logger.info("PPT generation completed successfully")
            return True
        except Exception as e:
            logger.error(f"PPT generation failed: {e}")
            return False

    def close(self):
        """Close presentations."""
        # Note: python-pptx Presentation objects don't have a close() method
        # They handle cleanup automatically
        logger.info("Presentations cleanup handled")

    def __enter__(self):
        """Context manager entry."""
        return self

    def __exit__(self, exc_type, exc_val, exc_tb):
        """Context manager exit."""
        self.close()


def generate_ppt(
    template_path: str,
    excel_data: Dict[str, Dict[int, Any]],
    mapping: Dict,
    output_path: str,
) -> bool:
    """
    Convenience function to generate PPT in one call.

    Args:
        template_path: Path to template PPTX
        excel_data: Data extracted from Excel
        mapping: Mapping configuration
        output_path: Path for output PPTX

    Returns:
        True if successful
    """
    with PPTGenerator(template_path, output_path) as generator:
        return generator.generate(excel_data, mapping)


if __name__ == "__main__":
    # Example usage
    template = "templates/App_Final_Sample_Deck 6.pptx"
    output = "output/generated_ppt.pptx"

    try:
        with PPTGenerator(template, output) as generator:
            generator.create_working_copy()
            # Update example
            generator.update_slide_text(0, 0, "Updated Title")
            generator.save()
            print(f"PPT generated: {output}")
    except Exception as e:
        print(f"Error: {e}")
