"""
Presentation Generator Pipeline
================================
Uses Hugging Face AI to convert text into a structured presentation,
then builds a .pptx file using python-pptx.

Requirements:
    pip install huggingface_hub python-pptx

Setup:
    1. Get your free HF token at huggingface.co → Settings → Access Tokens
    2. Set it as environment variable:
       export HF_TOKEN="hf_your_token_here"
    Or paste it directly in HF_TOKEN variable below.
"""

import os
import json
import re
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.chart.data import ChartData
from pptx.enum.chart import XL_CHART_TYPE
from huggingface_hub import InferenceClient

# ─────────────────────────────────────────────
# CONFIGURATION — edit these
# ─────────────────────────────────────────────

HF_TOKEN = os.getenv("HF_TOKEN", "")

# Model options (free on HF Inference API):
# "mistralai/Mistral-7B-Instruct-v0.3"   ← reliable, good JSON
# "meta-llama/Meta-Llama-3-8B-Instruct"  ← very capable
# "google/gemma-2-9b-it"                 ← good instruction following
HF_MODEL = "meta-llama/Meta-Llama-3-8B-Instruct"

# Your input text (or load from file)
INPUT_TEXT = """
Our company achieved record growth in 2024.
Revenue increased by 45% reaching $12 million.
We expanded to 3 new markets: Germany, Japan and Brazil.
Customer satisfaction score reached 94%.
Our team grew from 50 to 120 employees.
Key products: Analytics Dashboard (40% of revenue), 
Mobile App (35%), Enterprise API (25%).
Next year goals: reach $20M revenue, expand to 5 more countries,
launch AI-powered features, hire 80 more people.
Challenges: increasing competition, rising operational costs,
need for faster product development cycles.
"""

# Optional: path to a .pptx file to use as style template
# Set to None to use built-in style
TEMPLATE_PATH = None  # e.g. "my_template.pptx"

OUTPUT_PATH = "output_presentation.pptx"


# ─────────────────────────────────────────────
# STEP 1: Ask AI to structure the content
# ─────────────────────────────────────────────

def ask_ai_to_plan(text: str) -> dict:
    """Send text to HuggingFace model and get structured slide plan as JSON."""

    client = InferenceClient(api_key=HF_TOKEN)

    prompt = f"""You are a presentation designer. Convert the following text into presentation slides.

Return ONLY a valid JSON object, no explanation, no markdown, no backticks.
Use this exact format:
{{
  "title": "Presentation main title",
  "slides": [
    {{
      "title": "Slide title",
      "layout": "bullets",
      "bullets": ["point 1", "point 2", "point 3"]
    }},
    {{
      "title": "Slide with chart",
      "layout": "chart",
      "chart_type": "bar",
      "chart_title": "Chart label",
      "categories": ["Category A", "Category B", "Category C"],
      "values": [10, 20, 30],
      "bullets": ["insight about the data"]
    }}
  ]
}}

Rules:
- layout must be "bullets" or "chart"
- chart_type can be "bar", "pie", or "line"
- 4-6 slides total
- bullets: 3-5 short points per slide
- Use numbers from the text for charts when possible

Text to convert:
{text}

JSON:"""

    print("⏳ Asking AI to plan the presentation...")

    response = client.chat.completions.create(
        model=HF_MODEL,
        messages=[{"role": "user", "content": prompt}],
        max_tokens=1500,
        temperature=0.3,  # lower = more consistent/structured output
    )

    raw = response.choices[0].message.content.strip()
    print("✅ AI response received")

    # Clean up: remove markdown code fences if model added them
    raw = re.sub(r"```json|```", "", raw).strip()

    # Extract JSON if there's extra text around it
    match = re.search(r'\{.*\}', raw, re.DOTALL)
    if match:
        raw = match.group()

    try:
        data = json.loads(raw)
        print(f"✅ Parsed {len(data['slides'])} slides from AI response")
        return data
    except json.JSONDecodeError as e:
        print(f"❌ Failed to parse AI JSON: {e}")
        print("Raw response:", raw[:500])
        raise


# ─────────────────────────────────────────────
# STEP 2: Build the PPTX
# ─────────────────────────────────────────────

# Color palette (edit to match your style)
COLOR_BG_DARK = RGBColor(0x1E, 0x27, 0x61)  # navy
COLOR_BG_LIGHT = RGBColor(0xF4, 0xF6, 0xFF)  # light blue-white
COLOR_ACCENT = RGBColor(0x4A, 0x90, 0xD9)  # blue accent
COLOR_TEXT_DARK = RGBColor(0x1A, 0x1A, 0x2E)  # near black
COLOR_TEXT_LIGHT = RGBColor(0xFF, 0xFF, 0xFF)  # white


def add_title_slide(prs: Presentation, title: str):
    """Create a bold title slide with dark background."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank layout

    W = prs.slide_width
    H = prs.slide_height

    # Dark background
    bg = slide.shapes.add_shape(1, 0, 0, W, H)
    bg.fill.solid()
    bg.fill.fore_color.rgb = COLOR_BG_DARK
    bg.line.fill.background()

    # Accent bar
    bar = slide.shapes.add_shape(1, Inches(0.5), Inches(3.2), Inches(2), Pt(4))
    bar.fill.solid()
    bar.fill.fore_color.rgb = COLOR_ACCENT
    bar.line.fill.background()

    # Title text
    txBox = slide.shapes.add_textbox(Inches(0.5), Inches(2.2), Inches(8.5), Inches(1.5))
    tf = txBox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = title
    p.alignment = PP_ALIGN.LEFT
    run = p.runs[0]
    run.font.size = Pt(40)
    run.font.bold = True
    run.font.color.rgb = COLOR_TEXT_LIGHT
    run.font.name = "Calibri"

    # Subtitle
    sub = slide.shapes.add_textbox(Inches(0.5), Inches(3.6), Inches(8), Inches(0.8))
    sf = sub.text_frame
    sp = sf.paragraphs[0]
    sp.text = "AI-Generated Presentation"
    sp.runs[0].font.size = Pt(18)
    sp.runs[0].font.color.rgb = COLOR_ACCENT
    sp.runs[0].font.name = "Calibri"


def add_bullet_slide(prs: Presentation, title: str, bullets: list):
    """Create a clean content slide with bullet points."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank

    W = prs.slide_width
    H = prs.slide_height

    # Light background
    bg = slide.shapes.add_shape(1, 0, 0, W, H)
    bg.fill.solid()
    bg.fill.fore_color.rgb = COLOR_BG_LIGHT
    bg.line.fill.background()

    # Top accent strip
    strip = slide.shapes.add_shape(1, 0, 0, W, Inches(0.12))
    strip.fill.solid()
    strip.fill.fore_color.rgb = COLOR_BG_DARK
    strip.line.fill.background()

    # Left accent bar
    bar = slide.shapes.add_shape(1, Inches(0.4), Inches(0.9), Pt(4), Inches(0.55))
    bar.fill.solid()
    bar.fill.fore_color.rgb = COLOR_ACCENT
    bar.line.fill.background()

    # Title
    title_box = slide.shapes.add_textbox(Inches(0.6), Inches(0.85), Inches(8.5), Inches(0.7))
    tf = title_box.text_frame
    p = tf.paragraphs[0]
    p.text = title
    run = p.runs[0]
    run.font.size = Pt(28)
    run.font.bold = True
    run.font.color.rgb = COLOR_BG_DARK
    run.font.name = "Calibri"

    # Divider line
    line = slide.shapes.add_shape(1, Inches(0.5), Inches(1.55), Inches(9), Pt(1.5))
    line.fill.solid()
    line.fill.fore_color.rgb = RGBColor(0xCC, 0xCC, 0xDD)
    line.line.fill.background()

    # Bullets
    content_box = slide.shapes.add_textbox(Inches(0.7), Inches(1.8), Inches(8.8), Inches(5))
    tf = content_box.text_frame
    tf.word_wrap = True

    for i, bullet in enumerate(bullets):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = f"▸  {bullet}"
        p.space_before = Pt(8)
        run = p.runs[0]
        run.font.size = Pt(16)
        run.font.color.rgb = COLOR_TEXT_DARK
        run.font.name = "Calibri"


def add_chart_slide(prs: Presentation, slide_data: dict):
    """Create a slide with a chart and optional bullet insights."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    W = prs.slide_width
    H = prs.slide_height

    # Background
    bg = slide.shapes.add_shape(1, 0, 0, W, H)
    bg.fill.solid()
    bg.fill.fore_color.rgb = COLOR_BG_LIGHT
    bg.line.fill.background()

    # Top strip
    strip = slide.shapes.add_shape(1, 0, 0, W, Inches(0.12))
    strip.fill.solid()
    strip.fill.fore_color.rgb = COLOR_BG_DARK
    strip.line.fill.background()

    # Title
    title_box = slide.shapes.add_textbox(Inches(0.6), Inches(0.2), Inches(8.5), Inches(0.7))
    tf = title_box.text_frame
    p = tf.paragraphs[0]
    p.text = slide_data.get("title", "Data Overview")
    run = p.runs[0]
    run.font.size = Pt(28)
    run.font.bold = True
    run.font.color.rgb = COLOR_BG_DARK
    run.font.name = "Calibri"

    # Determine chart type
    chart_type_str = slide_data.get("chart_type", "bar").lower()
    chart_type_map = {
        "bar": XL_CHART_TYPE.BAR_CLUSTERED,
        "line": XL_CHART_TYPE.LINE,
        "pie": XL_CHART_TYPE.PIE,
    }
    chart_type = chart_type_map.get(chart_type_str, XL_CHART_TYPE.BAR_CLUSTERED)

    # Chart data
    chart_data = ChartData()
    chart_data.categories = slide_data.get("categories", ["A", "B", "C"])
    chart_data.add_series(
        slide_data.get("chart_title", "Values"),
        slide_data.get("values", [1, 2, 3])
    )

    # Add chart — left side if there are bullets, full width if not
    bullets = slide_data.get("bullets", [])
    if bullets:
        chart_left = Inches(0.4)
        chart_width = Inches(5.8)
    else:
        chart_left = Inches(1)
        chart_width = Inches(8)

    chart_shape = slide.shapes.add_chart(
        chart_type,
        chart_left, Inches(1.0),
        chart_width, Inches(5.2),
        chart_data
    )

    # Style chart
    chart = chart_shape.chart
    chart.has_legend = (chart_type_str == "pie")

    # Insight bullets on the right
    if bullets:
        insight_box = slide.shapes.add_textbox(Inches(6.4), Inches(1.5), Inches(3.0), Inches(4.5))
        tf = insight_box.text_frame
        tf.word_wrap = True

        # Label
        lp = tf.paragraphs[0]
        lp.text = "Key Insights"
        lp.runs[0].font.size = Pt(14)
        lp.runs[0].font.bold = True
        lp.runs[0].font.color.rgb = COLOR_BG_DARK

        for bullet in bullets:
            p = tf.add_paragraph()
            p.text = f"• {bullet}"
            p.space_before = Pt(6)
            run = p.runs[0]
            run.font.size = Pt(13)
            run.font.color.rgb = COLOR_TEXT_DARK
            run.font.name = "Calibri"


def build_presentation(data: dict, template_path: str = None) -> Presentation:
    """Build the full presentation from AI-structured data."""

    if template_path and os.path.exists(template_path):
        prs = Presentation(template_path)
        print(f"✅ Using template: {template_path}")
    else:
        prs = Presentation()
        # Set widescreen 16:9
        prs.slide_width = Inches(13.33)
        prs.slide_height = Inches(7.5)

    # Title slide
    add_title_slide(prs, data.get("title", "Presentation"))
    print("✅ Title slide created")

    # Content slides
    for i, slide_data in enumerate(data.get("slides", [])):
        layout = slide_data.get("layout", "bullets")
        title = slide_data.get("title", f"Slide {i + 1}")

        if layout == "chart":
            add_chart_slide(prs, slide_data)
            print(f"✅ Chart slide {i + 1}: {title}")
        else:
            bullets = slide_data.get("bullets", [])
            add_bullet_slide(prs, title, bullets)
            print(f"✅ Bullet slide {i + 1}: {title}")

    return prs


# ─────────────────────────────────────────────
# MAIN
# ─────────────────────────────────────────────

if __name__ == "__main__":
    print("=" * 50)
    print("  Presentation Generator — HuggingFace + pptx")
    print("=" * 50)

    # Step 1: AI planning
    slide_plan = ask_ai_to_plan(INPUT_TEXT)

    # (Optional) Print the plan so you can see what AI decided
    print("\n📋 AI Slide Plan:")
    print(json.dumps(slide_plan, indent=2))

    # Step 2: Build PPTX
    print("\n🔨 Building presentation...")
    prs = build_presentation(slide_plan, template_path=TEMPLATE_PATH)

    # Step 3: Save
    prs.save(OUTPUT_PATH)
    print(f"\n🎉 Done! Saved to: {OUTPUT_PATH}")