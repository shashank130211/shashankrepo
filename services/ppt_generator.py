"""
PPT Generator Service
Updates Tables and Charts based on Master Sheet instructions.
"""
import shutil
import logging
from pathlib import Path
from pptx import Presentation
from pptx.chart.data import CategoryChartData

logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)

class PPTGenerator:
    def __init__(self, template_path: str, output_path: str):
        self.template_path = Path(template_path)
        self.output_path = Path(output_path)
        
        if not self.template_path.exists():
            raise FileNotFoundError(f"Template not found: {template_path}")
            
        self.output_path.parent.mkdir(parents=True, exist_ok=True)
        self.working_prs = None

    def create_working_copy(self):
        temp_path = self.output_path.parent / ".temp_presentation.pptx"
        shutil.copy2(self.template_path, temp_path)
        self.working_prs = Presentation(str(temp_path))

    def update_table(self, slide_idx: int, table_idx: int, data: list):
        """
        Updates an existing table on the slide.
        """
        try:
            slide = self.working_prs.slides[slide_idx]
            # Find all table shapes
            tables = [s for s in slide.shapes if s.has_table]
            
            if table_idx >= len(tables):
                logger.warning(f"Slide {slide_idx + 1}: Table {table_idx + 1} not found.")
                return

            ppt_table = tables[table_idx].table
            
            # Loop through data and update cells
            # We iterate based on the size of the Excel data
            for r, row_data in enumerate(data):
                if r >= len(ppt_table.rows):
                    break # Excel has more rows than PPT table
                
                for c, value in enumerate(row_data):
                    if c >= len(ppt_table.columns):
                        break # Excel has more cols than PPT table
                    
                    # Update text while trying to preserve font style
                    cell = ppt_table.cell(r, c)
                    if cell.text_frame.paragraphs:
                        cell.text_frame.paragraphs[0].text = str(value)
                    else:
                        cell.text = str(value)
                        
            logger.info(f"Updated Slide {slide_idx + 1} Table {table_idx + 1}")
        except Exception as e:
            logger.error(f"Error updating table on Slide {slide_idx + 1}: {e}")

    def update_chart(self, slide_idx: int, chart_idx: int, data: list):
        """
        Updates an existing chart.
        Note: Data must include headers for categories/series.
        """
        try:
            slide = self.working_prs.slides[slide_idx]
            charts = [s for s in slide.shapes if s.has_chart]
            
            if chart_idx >= len(charts):
                logger.warning(f"Slide {slide_idx + 1}: Chart {chart_idx + 1} not found.")
                return

            chart = charts[chart_idx].chart
            chart_data = CategoryChartData()
            
            # Assuming row 0 is headers (Series Names) and col 0 is Categories
            # This logic depends highly on the specific chart type, 
            # but this handles standard Bar/Column charts.
            
            categories = [row[0] for row in data[1:]] # First column, skipping header
            chart_data.categories = categories
            
            # Add series
            headers = data[0]
            for col_idx in range(1, len(headers)): # Skip first col
                series_name = headers[col_idx]
                series_values = [row[col_idx] for row in data[1:]]
                chart_data.add_series(series_name, series_values)

            chart.replace_data(chart_data)
            logger.info(f"Updated Slide {slide_idx + 1} Chart {chart_idx + 1}")

        except Exception as e:
            logger.error(f"Error updating chart on Slide {slide_idx + 1}: {e}")

    def save(self):
        self.working_prs.save(str(self.output_path))

    def __enter__(self):
        return self

    def __exit__(self, exc_type, exc_val, exc_tb):
        pass