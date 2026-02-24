"""
builder.py
==========
Builds the .pptx file from the AI-generated slide plan.
Uses style settings from style.py.
"""

import os
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
from pptx.chart.data import ChartData
from pptx.enum.chart import XL_CHART_TYPE
import style
import config


def _add_background(slide, prs, color):
    """Add a solid color background to a slide."""
    bg = slide.shapes.add_shape(1, 0, 0, prs.slide_width, prs.slide_height)
    bg.fill.solid()
    bg.fill.fore_color.rgb = color
    bg.line.fill.background()
    return bg


def _add_top_strip(slide, prs):
    """Add a dark accent strip at the top of a slide."""
    strip = slide.shapes.add_shape(1, 0, 0, prs.slide_width, style.STRIP_HEIGHT)
    strip.fill.solid()
    strip.fill.fore_color.rgb = style.COLOR_BG_DARK
    strip.line.fill.background()


def add_title_slide(prs: Presentation, title: str):
    """Create a bold title slide with dark background."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    _add_background(slide, prs, style.COLOR_BG_DARK)

    # Accent bar
    bar = slide.shapes.add_shape(1, style.MARGIN_LEFT, style.TITLE_SLIDE_ACCENT_TOP, Inches(2), Pt(4))
    bar.fill.solid()
    bar.fill.fore_color.rgb = style.COLOR_ACCENT
    bar.line.fill.background()

    # Title text
    txBox = slide.shapes.add_textbox(style.MARGIN_LEFT, style.TITLE_SLIDE_TEXT_TOP, Inches(8.5), Inches(1.5))
    tf = txBox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = title
    p.alignment = PP_ALIGN.LEFT
    run = p.runs[0]
    run.font.size = style.SIZE_MAIN_TITLE
    run.font.bold = True
    run.font.color.rgb = style.COLOR_TEXT_LIGHT
    run.font.name = style.FONT_TITLE

    # Subtitle
    sub = slide.shapes.add_textbox(style.MARGIN_LEFT, style.TITLE_SLIDE_SUB_TOP, Inches(8), Inches(0.8))
    sf = sub.text_frame
    sp = sf.paragraphs[0]
    sp.text = "AI-Generated Presentation"
    sp.runs[0].font.size = style.SIZE_SUBTITLE
    sp.runs[0].font.color.rgb = style.COLOR_ACCENT
    sp.runs[0].font.name = style.FONT_ACCENT


def add_bullet_slide(prs: Presentation, title: str, bullets: list):
    """Create a clean content slide with bullet points."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    _add_background(slide, prs, style.COLOR_BG_LIGHT)
    _add_top_strip(slide, prs)

    # Left accent bar
    bar = slide.shapes.add_shape(1, Inches(0.4), style.CONTENT_TITLE_TOP, Pt(4), Inches(0.55))
    bar.fill.solid()
    bar.fill.fore_color.rgb = style.COLOR_ACCENT
    bar.line.fill.background()

    # Title
    title_box = slide.shapes.add_textbox(Inches(0.6), style.CONTENT_TITLE_TOP, Inches(8.5), Inches(0.7))
    tf = title_box.text_frame
    p = tf.paragraphs[0]
    p.text = title
    run = p.runs[0]
    run.font.size = style.SIZE_SLIDE_TITLE
    run.font.bold = True
    run.font.color.rgb = style.COLOR_BG_DARK
    run.font.name = style.FONT_TITLE

    # Divider line
    line = slide.shapes.add_shape(1, style.MARGIN_LEFT, style.CONTENT_DIVIDER_TOP, Inches(9), Pt(1.5))
    line.fill.solid()
    line.fill.fore_color.rgb = style.COLOR_DIVIDER
    line.line.fill.background()

    # Bullets
    content_box = slide.shapes.add_textbox(Inches(0.7), style.CONTENT_BODY_TOP, Inches(8.8), Inches(5))
    tf = content_box.text_frame
    tf.word_wrap = True

    for i, bullet in enumerate(bullets):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = f"{style.BULLET_SYMBOL}{bullet}"
        p.space_before = Pt(8)
        run = p.runs[0]
        run.font.size = style.SIZE_BULLET
        run.font.color.rgb = style.COLOR_TEXT_DARK
        run.font.name = style.FONT_BODY


def add_chart_slide(prs: Presentation, slide_data: dict):
    """Create a slide with a chart and optional bullet insights."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    _add_background(slide, prs, style.COLOR_BG_LIGHT)
    _add_top_strip(slide, prs)

    # Title
    title_box = slide.shapes.add_textbox(Inches(0.6), style.MARGIN_TOP, Inches(8.5), Inches(0.7))
    tf = title_box.text_frame
    p = tf.paragraphs[0]
    p.text = slide_data.get("title", "Data Overview")
    run = p.runs[0]
    run.font.size = style.SIZE_SLIDE_TITLE
    run.font.bold = True
    run.font.color.rgb = style.COLOR_BG_DARK
    run.font.name = style.FONT_TITLE

    # Chart type mapping
    chart_type_str = slide_data.get("chart_type", "bar").lower()
    chart_type_map = {
        "bar":  XL_CHART_TYPE.BAR_CLUSTERED,
        "line": XL_CHART_TYPE.LINE,
        "pie":  XL_CHART_TYPE.PIE,
    }
    chart_type = chart_type_map.get(chart_type_str, XL_CHART_TYPE.BAR_CLUSTERED)

    # Chart data
    chart_data = ChartData()
    chart_data.categories = slide_data.get("categories", ["A", "B", "C"])
    chart_data.add_series(
        slide_data.get("chart_title", "Values"),
        slide_data.get("values", [1, 2, 3])
    )

    # Position: left side if bullets, full width if not
    bullets = slide_data.get("bullets", [])
    chart_left  = Inches(0.4) if bullets else Inches(1)
    chart_width = Inches(5.8) if bullets else Inches(8)

    chart_shape = slide.shapes.add_chart(
        chart_type,
        chart_left, Inches(1.0),
        chart_width, Inches(5.2),
        chart_data
    )

    chart = chart_shape.chart
    chart.has_legend = (chart_type_str == "pie")

    # Insight bullets on the right
    if bullets:
        insight_box = slide.shapes.add_textbox(Inches(6.4), Inches(1.5), Inches(3.0), Inches(4.5))
        tf = insight_box.text_frame
        tf.word_wrap = True

        lp = tf.paragraphs[0]
        lp.text = "Key Insights"
        lp.runs[0].font.size = style.SIZE_LABEL
        lp.runs[0].font.bold = True
        lp.runs[0].font.color.rgb = style.COLOR_BG_DARK

        for bullet in bullets:
            p = tf.add_paragraph()
            p.text = f"• {bullet}"
            p.space_before = Pt(6)
            run = p.runs[0]
            run.font.size = style.SIZE_INSIGHT
            run.font.color.rgb = style.COLOR_TEXT_DARK
            run.font.name = style.FONT_BODY


def build_presentation(data: dict) -> Presentation:
    """Build the full presentation from AI-structured data."""

    if config.TEMPLATE_PATH and os.path.exists(config.TEMPLATE_PATH):
        prs = Presentation(config.TEMPLATE_PATH)
        print(f"✅ Using template: {config.TEMPLATE_PATH}")
    else:
        prs = Presentation()
        prs.slide_width  = style.SLIDE_WIDTH
        prs.slide_height = style.SLIDE_HEIGHT

    # Title slide
    add_title_slide(prs, data.get("title", "Presentation"))
    print("✅ Title slide created")

    # Content slides
    for i, slide_data in enumerate(data.get("slides", [])):
        layout = slide_data.get("layout", "bullets")
        title  = slide_data.get("title", f"Slide {i+1}")

        if layout == "chart":
            add_chart_slide(prs, slide_data)
            print(f"✅ Chart slide {i+1}: {title}")
        else:
            bullets = slide_data.get("bullets", [])
            add_bullet_slide(prs, title, bullets)
            print(f"✅ Bullet slide {i+1}: {title}")

    return prs