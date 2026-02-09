"""
PPT Template Inspector
Helps you identify placeholder indices in your PowerPoint template.

This script scans your template and shows you:
- How many text boxes are on each slide
- The order of text boxes (indices)
- Current text content
- Shape names and properties

Usage:
    python inspect_template.py

This helps you configure ppt_mapping.json correctly.
"""

import logging
from pathlib import Path
from pptx import Presentation

logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)


def inspect_template(template_path: str):
    """
    Inspect a PowerPoint template and display its structure.

    Args:
        template_path: Path to the template PPTX file
    """
    try:
        prs = Presentation(template_path)
        template_name = Path(template_path).name

        print("\n" + "=" * 80)
        print(f"TEMPLATE INSPECTOR: {template_name}")
        print("=" * 80)
        print(f"\nTotal slides: {len(prs.slides)}")
        print()

        for slide_idx, slide in enumerate(prs.slides):
            print(f"\n{'─' * 80}")
            print(f"SLIDE {slide_idx} (0-based index: {slide_idx})")
            print(f"{'─' * 80}")

            # Get all shapes
            text_shapes = [
                shape for shape in slide.shapes if hasattr(shape, "text_frame")
            ]

            if not text_shapes:
                print("  (No text shapes found)")
                continue

            print(f"\n  Total text shapes: {len(text_shapes)}\n")

            for placeholder_idx, shape in enumerate(text_shapes):
                print(f"  [{placeholder_idx}] {shape.name}")
                print(f"      │")
                print(f"      ├─ Type: {shape.shape_type}")
                print(f"      ├─ Has placeholder: {shape.is_placeholder if hasattr(shape, 'is_placeholder') else 'N/A'}")

                # Get text content
                if shape.text_frame:
                    text_content = shape.text_frame.text[:100]
                    if len(shape.text_frame.text) > 100:
                        text_content += "..."
                    print(f"      ├─ Current text: \"{text_content}\"")

                # Get position and size
                print(f"      ├─ Position: ({shape.left}, {shape.top})")
                print(f"      └─ Size: {shape.width} x {shape.height}")
                print()

        print("\n" + "=" * 80)
        print("CONFIGURATION GUIDE")
        print("=" * 80)
        print("""
Use these indices in your ppt_mapping.json:

Example - To update Slide 0, Placeholder 1:

{
  "mappings": [
    {
      "id": "slide_1",
      "slide_index": 0,
      "elements": [
        {
          "type": "text",
          "placeholder_index": 1,
          "excel_sheet": "Sheet1",
          "excel_cell": "A1"
        }
      ]
    }
  ]
}

Note:
- slide_index: 0 = first slide, 1 = second slide, etc.
- placeholder_index: 0 = first text box, 1 = second text box, etc.
- The order is based on PowerPoint's internal ordering (may differ from visual position)
""")
        print("=" * 80 + "\n")

    except FileNotFoundError:
        logger.error(f"Template not found: {template_path}")
    except Exception as e:
        logger.error(f"Error inspecting template: {e}")


def find_excel_cells_in_template(template_path: str, pattern: str = "{{") -> dict:
    """
    Find placeholder patterns in template (e.g., {{A1}}, {{cell:B2}}).
    This helps if your template uses text placeholders.

    Args:
        template_path: Path to template
        pattern: Pattern to search for (default: "{{")

    Returns:
        Dictionary of found patterns and their locations
    """
    found_patterns = {}

    try:
        prs = Presentation(template_path)

        for slide_idx, slide in enumerate(prs.slides):
            for shape_idx, shape in enumerate(slide.shapes):
                if hasattr(shape, "text_frame"):
                    text = shape.text_frame.text
                    if pattern in text:
                        found_patterns[f"Slide {slide_idx}, Shape {shape_idx}"] = text

        if found_patterns:
            print("\nFound placeholder patterns:")
            for location, text in found_patterns.items():
                print(f"  {location}: {text}")
        else:
            print(f"\nNo patterns with '{pattern}' found in template")

    except Exception as e:
        logger.error(f"Error searching patterns: {e}")

    return found_patterns


def main():
    """Main entry point."""
    template_path = "templates/App_Final_Sample_Deck 6.pptx"

    if not Path(template_path).exists():
        print(f"Error: Template not found at {template_path}")
        print(f"Please ensure your template is in the templates/ folder")
        return

    # Run template inspection
    inspect_template(template_path)

    # Optional: Look for placeholder patterns
    find_excel_cells_in_template(template_path, pattern="{{")


if __name__ == "__main__":
    main()
