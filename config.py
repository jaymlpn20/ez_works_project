"""Configuration paths for the PPT transfer pipeline."""
import os

BASE_DIR = os.path.dirname(os.path.abspath(__file__))

# Input: your source presentation
INPUT_PPTX = os.path.join(BASE_DIR, "Source_2 Row 5 Column (1).pptx")

# Folder containing template PPTX files (multiple templates to choose from)
TEMPLATES_DIR = os.path.join(BASE_DIR, "templates")

# Extracted content output
EXTRACTED_JSON = os.path.join(BASE_DIR, "extracted_content.json")

# Selected template name is saved here
SELECTED_TEMPLATE_FILE = os.path.join(BASE_DIR, "selected_template.txt")

# Final output presentation
OUTPUT_DIR = os.path.join(BASE_DIR, "output")
FINAL_PPTX = os.path.join(OUTPUT_DIR, "final_presentation.pptx")
