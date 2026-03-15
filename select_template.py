"""
Part 3: Template Selection.
Score templates based on extracted content needs and template capabilities.
"""
from analyze_templates import analyze_all_templates


def count_content_needs(extracted_data):
    """From extracted content, count what we need: titles, body, bullets, etc."""
    needs = {"title": 0, "body": 0, "bullet_paragraphs": 0, "slides": extracted_data["slide_count"]}
    for slide in extracted_data.get("slides", []):
        if slide.get("titles"):
            needs["title"] += 1
        if slide.get("body_text"):
            needs["body"] += len(slide["body_text"])
        needs["bullet_paragraphs"] += len(slide.get("bullet_points", []))
    return needs


def score_template(analysis, needs):
    """
    Score one template against content needs.
    Higher = better fit.
    - Has title placeholder
    - Has body placeholder
    - Number of layouts (more flexibility)
    - No load error
    """
    if analysis.get("error"):
        return 0.0, "Template failed to load."
    score = 0.0
    reasons = []
    supported = set(analysis.get("supported_content_types", []))
    layouts = analysis.get("layouts", [])

    if "title" in supported:
        score += 30
        reasons.append("has title placeholder")
    if "body" in supported:
        score += 40
        reasons.append("has body placeholder")
    if "text" in supported:
        score += 20
        reasons.append("supports text")
    # More layouts = more flexibility for different slide types
    layout_count = analysis.get("layout_count", 0)
    score += min(layout_count * 2, 20)
    reasons.append(f"{layout_count} layouts")

    return score, "; ".join(reasons)


def select_best_template(templates_dir, extracted_data):
    """
    Analyze all templates, score them, return the best one and reasoning.
    Returns: (best_template_path, best_template_name, reasoning_string, all_scores)
    """
    analyses = analyze_all_templates(templates_dir)
    if not analyses:
        raise FileNotFoundError(f"No template PPTX files found in {templates_dir}")

    needs = count_content_needs(extracted_data)
    scored = []
    for a in analyses:
        s, reason = score_template(a, needs)
        scored.append((s, reason, a))

    scored.sort(key=lambda x: -x[0])
    best_score, best_reason, best_analysis = scored[0]
    return (
        best_analysis["path"],
        best_analysis["name"],
        f"Score: {best_score}. {best_reason}",
        [(a["name"], s, r) for s, r, a in scored],
    )
