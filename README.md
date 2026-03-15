# PPTX Content Extraction & Template-Based Presentation Generation

This project implements the assessment pipeline: **extract** content from an input PPTX → **analyze** multiple templates → **select** the best template → **generate** a new presentation in that template.

## Overall Approach

1. **Content extraction (Part 1)**  
   We open the input PPTX with `python-pptx`, iterate every slide and every shape. For each shape with a text frame we capture: placeholder type (title/body), full text, and per-paragraph level and text (for bullets). Result is written to `extracted_content.json`.

2. **Template analysis (Part 2)**  
   For each PPTX in the `templates/` folder we inspect all slide layouts and their placeholders. We record layout names, placeholder indices, and supported content types (title, body, text, etc.).

3. **Template selection (Part 3)**  
   We score each template from the analysis:
   - **+30** if it has a title placeholder  
   - **+40** if it has a body placeholder  
   - **+20** if it supports general text  
   - **+2 per layout** (capped at 20) for layout flexibility  
   Templates that fail to load get score 0. The template with the **highest score** is chosen. The selected template name is saved to `selected_template.txt`, and the reasoning is documented here and in the code.

4. **Final presentation generation (Part 4)**  
   We open the selected template PPTX and add one new slide per slide in the extracted content. For each slide we pick an appropriate layout (title vs title+content) and fill placeholder 0 with the title and placeholder 1 with body text and/or bullet points. Output is written to `output/final_presentation.pptx`.

## Why the Chosen Template Was Selected

The selection is **automatic** and based on the scoring above. The template that best supports titles, body text, and multiple layouts gets the highest score. After you run the pipeline, the exact chosen template name is in `selected_template.txt` and the reasoning (score + short explanation) is printed by `main.py`. If you use both `minimal_template.pptx` and `template_sample_output.pptx`, the sample output template will typically win because it has more layouts and full placeholder support.

## How to Run

### Prerequisites

- Python 3.7+
- Install dependencies:  
  `pip install -r requirements.txt`

### One-time setup (templates)

- The script ensures a `templates/` folder and creates a minimal template. It also copies `Output_2 Row 5 Column (1).pptx` into `templates/` as `template_sample_output.pptx` if present.
- You can add more PPTX files under `templates/` to have more candidates; the pipeline will analyze and score all of them.

### Run the full pipeline

```bash
python main.py
```

This will:

1. Extract content from `Source_2 Row 5 Column (1).pptx` → `extracted_content.json`
2. Analyze every template in `templates/`
3. Select the best template and write its name to `selected_template.txt`
4. Generate `output/final_presentation.pptx`

### Input/Output

- **Input:** `Source_2 Row 5 Column (1).pptx` (configurable in `config.py`)
- **Templates:** all `.pptx` files in `templates/`
- **Output:**  
  - `extracted_content.json` — structured extraction (Part 1)  
  - `selected_template.txt` — chosen template name (Part 3)  
  - `output/final_presentation.pptx` — final deck (Part 4)

## Libraries Used

- **python-pptx** (≥0.6.23): read and write PPTX files, access slides, layouts, placeholders, and text frames.

## Project Structure

- `config.py` — paths for input, templates dir, extracted JSON, selected template file, output PPTX  
- `extract_content.py` — Part 1: extract content to JSON  
- `analyze_templates.py` — Part 2: analyze template layouts and content types  
- `select_template.py` — Part 3: score and select best template  
- `generate_presentation.py` — Part 4: build final PPTX from selected template  
- `create_templates.py` — ensure `templates/` has at least a minimal template and optional sample output copy  
- `main.py` — run the full pipeline
