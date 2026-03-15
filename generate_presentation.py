"""
Part 4: Final Presentation Generation.
Rebuild the presentation in the selected template with titles, body, bullets.
"""
import os
from pptx import Presentation
from pptx.util import Pt


def find_layout_by_name(prs, preferred_names=("Title and Content", "Title and Text", "Content", "Title")):
    """Get first matching layout by name for content slides."""
    for name in preferred_names:
        for layout in prs.slide_layouts:
            if name.lower() in (layout.name or "").lower():
                return layout
    return prs.slide_layouts[1] if len(prs.slide_layouts) > 1 else prs.slide_layouts[0]


def find_title_layout(prs):
    """Get layout for title slide (usually first)."""
    for layout in prs.slide_layouts:
        if "title" in (layout.name or "").lower() and "content" not in (layout.name or "").lower():
            return layout
    return prs.slide_layouts[0]


def set_placeholder_text(slide, idx, text):
    """Set text in placeholder by index (0=title, 1=body)."""
    try:
        ph = slide.placeholders[idx]
        if ph.has_text_frame:
            ph.text_frame.clear()
            p = ph.text_frame.paragraphs[0]
            p.text = text or ""
    except (KeyError, IndexError):
        pass


def set_body_with_bullets(slide, body_text, bullet_points):
    """Set body placeholder with optional bullet list. Use placeholder 1 if available."""
    try:
        ph = slide.placeholders[1]
    except (KeyError, IndexError):
        return
    if not ph.has_text_frame:
        return
    tf = ph.text_frame
    tf.clear()
    # Prefer structured bullets if we have them; else use body_text lines
    if bullet_points:
        for i, item in enumerate(bullet_points):
            if isinstance(item, dict):
                level = item.get("level", 0)
                text = item.get("text", "")
            else:
                level, text = 0, str(item)
            if i == 0:
                p = tf.paragraphs[0]
            else:
                p = tf.add_paragraph()
            p.text = text
            p.level = level
            if level > 0:
                p.bullet = True
    elif body_text:
        for i, line in enumerate(body_text):
            if i == 0:
                p = tf.paragraphs[0]
            else:
                p = tf.add_paragraph()
            p.text = line


def generate_presentation(extracted_data, template_path, output_path):
    """
    Create a new PPTX from template and fill with extracted content.
    """
    os.makedirs(os.path.dirname(output_path) or ".", exist_ok=True)
    prs = Presentation(template_path)
    content_layout = find_layout_by_name(prs)
    title_layout = find_title_layout(prs)

    for i, slide_data in enumerate(extracted_data.get("slides", [])):
        titles = slide_data.get("titles", [])
        body_text = slide_data.get("body_text", [])
        bullet_points = slide_data.get("bullet_points", [])
        title_text = titles[0] if titles else f"Slide {i + 1}"

        if i == 0 and not body_text and not bullet_points:
            layout = title_layout
        else:
            layout = content_layout

        slide = prs.slides.add_slide(layout)
        set_placeholder_text(slide, 0, title_text)
        set_body_with_bullets(slide, body_text, bullet_points)

    prs.save(output_path)
    return output_path
