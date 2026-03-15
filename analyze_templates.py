"""
Part 2: Template Analysis.
For each template PPTX: identify layouts, content types, and collect metadata.
"""
import os
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE


def get_placeholder_type_name(shape):
    if not getattr(shape, "is_placeholder", False):
        return None
    try:
        idx = shape.placeholder_format.idx
        names = {0: "title", 1: "body", 2: "centered_title", 3: "subtitle", 4: "object"}
        return names.get(idx, f"placeholder_{idx}")
    except Exception:
        return None


def analyze_slide_layout(layout):
    """Analyze a single slide layout: placeholders and content types."""
    placeholders = []
    content_types = set()
    for shape in layout.placeholders:
        ph_type = get_placeholder_type_name(shape)
        if ph_type:
            placeholders.append({"idx": shape.placeholder_format.idx, "type": ph_type})
            content_types.add(ph_type)
        if shape.has_text_frame:
            content_types.add("text")
    return {
        "name": layout.name,
        "placeholders": placeholders,
        "content_types": list(content_types),
    }


def analyze_template(pptx_path):
    """
    Analyze one template PPTX: layouts and supported content types.
    Returns a dict with template path, layout count, and per-layout analysis.
    """
    prs = Presentation(pptx_path)
    layouts = []
    all_content_types = set()
    for layout in prs.slide_layouts:
        info = analyze_slide_layout(layout)
        layouts.append(info)
        all_content_types.update(info["content_types"])

    return {
        "path": pptx_path,
        "name": os.path.basename(pptx_path),
        "layout_count": len(layouts),
        "layouts": layouts,
        "supported_content_types": list(all_content_types),
    }


def analyze_all_templates(templates_dir):
    """Analyze all PPTX files in templates_dir."""
    if not os.path.isdir(templates_dir):
        return []
    analyses = []
    for f in sorted(os.listdir(templates_dir)):
        if f.endswith(".pptx") and not f.startswith("~"):
            path = os.path.join(templates_dir, f)
            try:
                analyses.append(analyze_template(path))
            except Exception as e:
                analyses.append({"path": path, "name": f, "error": str(e)})
    return analyses
