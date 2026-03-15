"""
End-to-end pipeline: Extract → Analyze templates → Select best → Generate output.
"""
import os

from config import (
    INPUT_PPTX,
    TEMPLATES_DIR,
    EXTRACTED_JSON,
    SELECTED_TEMPLATE_FILE,
    OUTPUT_DIR,
    FINAL_PPTX,
)
from extract_content import run_extraction
from select_template import select_best_template
from generate_presentation import generate_presentation
from create_templates import create_minimal_template, copy_sample_output_to_templates


def main():
    # Ensure we have at least one template
    create_minimal_template()
    copy_sample_output_to_templates()
    templates = [f for f in os.listdir(TEMPLATES_DIR) if f.endswith(".pptx") and not f.startswith("~")]
    if not templates:
        raise FileNotFoundError("No template PPTX files in templates/. Run create_templates.py first.")

    # Part 1: Extract content from input
    print("Part 1: Extracting content from input PPTX...")
    extracted = run_extraction(INPUT_PPTX, EXTRACTED_JSON)
    print(f"  -> Extracted {extracted['slide_count']} slides -> {EXTRACTED_JSON}")

    # Part 2 & 3: Analyze templates and select best
    print("Part 2 & 3: Analyzing templates and selecting best...")
    template_path, template_name, reasoning, all_scores = select_best_template(TEMPLATES_DIR, extracted)
    with open(SELECTED_TEMPLATE_FILE, "w", encoding="utf-8") as f:
        f.write(template_name)
    print(f"  -> Selected: {template_name}")
    print(f"  -> Reasoning: {reasoning}")
    print(f"  -> Saved to {SELECTED_TEMPLATE_FILE}")

    # Part 4: Generate final presentation
    print("Part 4: Generating final presentation...")
    generate_presentation(extracted, template_path, FINAL_PPTX)
    print(f"  -> Output: {FINAL_PPTX}")
    print("Done.")


if __name__ == "__main__":
    main()
