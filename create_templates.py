"""
One-time setup: ensure templates folder has at least one minimal template.
You can also copy 'Output_2 Row 5 Column (1).pptx' into templates/ as a second template.
"""
import os
from pptx import Presentation
from pptx.util import Inches

from config import TEMPLATES_DIR, BASE_DIR


def create_minimal_template():
    """Create a minimal template with title and content layout."""
    os.makedirs(TEMPLATES_DIR, exist_ok=True)
    path = os.path.join(TEMPLATES_DIR, "minimal_template.pptx")
    if os.path.exists(path):
        return path
    prs = Presentation()
    # Use built-in layout 1 (usually "Title and Content")
    prs.slides.add_slide(prs.slide_layouts[0])
    prs.save(path)
    return path


def copy_sample_output_to_templates():
    """Copy the sample output PPTX into templates folder as an optional second template."""
    src = os.path.join(BASE_DIR, "Output_2 Row 5 Column (1).pptx")
    if not os.path.exists(src):
        return None
    os.makedirs(TEMPLATES_DIR, exist_ok=True)
    dst = os.path.join(TEMPLATES_DIR, "template_sample_output.pptx")
    if os.path.exists(dst):
        return dst
    import shutil
    shutil.copy2(src, dst)
    return dst


if __name__ == "__main__":
    create_minimal_template()
    copy_sample_output_to_templates()
    print("Templates folder ready:", TEMPLATES_DIR)
    print("Contents:", os.listdir(TEMPLATES_DIR))
