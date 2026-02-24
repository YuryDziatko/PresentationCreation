"""
style.py
========
All visual design settings for your presentation.
Edit this file to match your desired style.

Colors are in RGB hex format: RGBColor(R, G, B)
Sizes are in Points (Pt) or Inches (Inches)
"""

from pptx.dml.color import RGBColor
from pptx.util import Pt, Inches

# ─────────────────────────────────────────────
# COLOR PALETTE
# ─────────────────────────────────────────────
# Pick a theme that matches your topic:
#
# THEME OPTIONS (uncomment one block):
#
# --- Midnight Executive (navy/blue) ---
COLOR_BG_DARK    = RGBColor(0x1E, 0x27, 0x61)  # navy
COLOR_BG_LIGHT   = RGBColor(0xF4, 0xF6, 0xFF)  # light blue-white
COLOR_ACCENT     = RGBColor(0x4A, 0x90, 0xD9)  # blue accent
COLOR_TEXT_DARK  = RGBColor(0x1A, 0x1A, 0x2E)  # near black
COLOR_TEXT_LIGHT = RGBColor(0xFF, 0xFF, 0xFF)  # white
COLOR_DIVIDER    = RGBColor(0xCC, 0xCC, 0xDD)  # light divider line

# --- Coral Energy (coral/gold) ---
# COLOR_BG_DARK    = RGBColor(0x2F, 0x3C, 0x7E)  # navy
# COLOR_BG_LIGHT   = RGBColor(0xFF, 0xF9, 0xF0)  # warm white
# COLOR_ACCENT     = RGBColor(0xF9, 0x61, 0x67)  # coral
# COLOR_TEXT_DARK  = RGBColor(0x1A, 0x1A, 0x2E)
# COLOR_TEXT_LIGHT = RGBColor(0xFF, 0xFF, 0xFF)
# COLOR_DIVIDER    = RGBColor(0xF9, 0xE7, 0x95)

# --- Forest & Moss (green) ---
# COLOR_BG_DARK    = RGBColor(0x2C, 0x5F, 0x2D)  # forest green
# COLOR_BG_LIGHT   = RGBColor(0xF5, 0xF9, 0xF5)  # light green-white
# COLOR_ACCENT     = RGBColor(0x97, 0xBC, 0x62)  # moss green
# COLOR_TEXT_DARK  = RGBColor(0x1A, 0x2E, 0x1A)
# COLOR_TEXT_LIGHT = RGBColor(0xFF, 0xFF, 0xFF)
# COLOR_DIVIDER    = RGBColor(0xCC, 0xDD, 0xCC)

# --- Warm Terracotta ---
# COLOR_BG_DARK    = RGBColor(0xB8, 0x50, 0x42)  # terracotta
# COLOR_BG_LIGHT   = RGBColor(0xF9, 0xF6, 0xF0)  # sand
# COLOR_ACCENT     = RGBColor(0xA7, 0xBE, 0xAE)  # sage
# COLOR_TEXT_DARK  = RGBColor(0x2E, 0x1A, 0x1A)
# COLOR_TEXT_LIGHT = RGBColor(0xFF, 0xFF, 0xFF)
# COLOR_DIVIDER    = RGBColor(0xE7, 0xE8, 0xD1)

# ─────────────────────────────────────────────
# TYPOGRAPHY
# ─────────────────────────────────────────────

FONT_TITLE   = "Calibri"   # font for slide titles
FONT_BODY    = "Calibri"   # font for bullet points and body text
FONT_ACCENT  = "Calibri"   # font for labels and small text

# Font sizes
SIZE_MAIN_TITLE  = Pt(40)  # title on the first slide
SIZE_SLIDE_TITLE = Pt(28)  # title on content slides
SIZE_BULLET      = Pt(16)  # bullet point text
SIZE_INSIGHT     = Pt(13)  # insight text next to charts
SIZE_LABEL       = Pt(14)  # small labels
SIZE_SUBTITLE    = Pt(18)  # subtitle on title slide

# ─────────────────────────────────────────────
# LAYOUT & SPACING
# ─────────────────────────────────────────────

SLIDE_WIDTH  = Inches(13.33)   # widescreen 16:9
SLIDE_HEIGHT = Inches(7.5)

MARGIN_LEFT  = Inches(0.5)    # left margin
MARGIN_TOP   = Inches(0.2)    # top margin

# Title slide
TITLE_SLIDE_TEXT_TOP    = Inches(2.2)
TITLE_SLIDE_ACCENT_TOP  = Inches(3.2)
TITLE_SLIDE_SUB_TOP     = Inches(3.6)

# Content slides
CONTENT_TITLE_TOP    = Inches(0.85)
CONTENT_DIVIDER_TOP  = Inches(1.55)
CONTENT_BODY_TOP     = Inches(1.8)

# Top accent strip height
STRIP_HEIGHT = Inches(0.12)

# ─────────────────────────────────────────────
# BULLET STYLE
# ─────────────────────────────────────────────

BULLET_SYMBOL = "▸  "   # character before each bullet point
                        # alternatives: "•  ", "→  ", "–  ", "★  "