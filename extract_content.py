"""
Part 1: Content Extraction from input PPTX.
Extracts slide titles, body text, bullet points, and metadata to JSON.
"""
import json
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.util import Emu


def get_placeholder_type(shape):
    """Get placeholder type name if available."""
    if not shape.is_placeholder:
        return None
    try:
        phf = shape.placeholder_format
        idx = phf.idx
        # Common: 0=title, 1=body, 2=center title, etc.
        type_names = {0: "title", 1: "body", 2: "centered_title", 3: "subtitle"}
        return type_names.get(idx, f"placeholder_{idx}")
    except Exception:
        return "placeholder_unknown"


def shape_to_dict(shape, slide_idx):
    """Convert a shape to a serializable dict with text and metadata."""
    info = {
        "name": shape.name,
        "shape_type": str(shape.shape_type) if hasattr(shape, "shape_type") else None,
        "placeholder_type": get_placeholder_type(shape),
        "slide_index": slide_idx,
    }
    if shape.has_text_frame:
        lines = []
        for para in shape.text_frame.paragraphs:
            level = para.level
            text = para.text.strip()
            if text:
                is_bullet = para.level > 0 or getattr(para, "bullet", False)
                lines.append({"level": level, "text": text, "is_bullet": is_bullet})
        info["paragraphs"] = lines
        info["full_text"] = shape.text.strip()
    if hasattr(shape, "left") and shape.left is not None:
        info["position_emu"] = {"left": shape.left, "top": shape.top}
        info["position_inch"] = {
            "left": round(shape.left / 914400, 4),
            "top": round(shape.top / 914400, 4),
        }
    return info


def extract_all_shapes(slide, slide_idx):
    """Extract all shapes (placeholders and text boxes) from a slide."""
    shapes_data = []
    for shape in slide.shapes:
        if shape.has_text_frame and shape.text.strip():
            shapes_data.append(shape_to_dict(shape, slide_idx))
    return shapes_data


def extract_content(pptx_path):
    """
    Extract all meaningful content and metadata from a PPTX file.
    Returns a dict suitable for JSON output.
    """
    prs = Presentation(pptx_path)
    slides_data = []
    for i, slide in enumerate(prs.slides, start=1):
        slide_info = {
            "slide_number": i,
            "layout_name": slide.slide_layout.name if slide.slide_layout else None,
            "shapes": extract_all_shapes(slide, i),
            "titles": [],
            "body_text": [],
            "bullet_points": [],
        }
        for shp in slide.shapes:
            if not shp.has_text_frame:
                continue
            text = shp.text.strip()
            if not text:
                continue
            ph_type = get_placeholder_type(shp)
            if ph_type == "title" or (ph_type is None and "title" in (shp.name or "").lower()):
                slide_info["titles"].append(text)
            else:
                slide_info["body_text"].append(text)
            for para in shp.text_frame.paragraphs:
                if para.text.strip():
                    slide_info["bullet_points"].append(
                        {"level": para.level, "text": para.text.strip()}
                    )
        slides_data.append(slide_info)

    return {
        "source_file": pptx_path,
        "slide_count": len(slides_data),
        "slides": slides_data,
    }


def run_extraction(pptx_path, output_json_path):
    """Extract content and write to JSON file."""
    data = extract_content(pptx_path)
    with open(output_json_path, "w", encoding="utf-8") as f:
        json.dump(data, f, indent=2, ensure_ascii=False)
    return data
