"""
config.py
=========
ALL your settings in one place.
This is the only file you need to edit before running.
"""

import os

# ─────────────────────────────────────────────
# AI MODEL SETTINGS
# ─────────────────────────────────────────────

# Your HuggingFace token - set it as environment variable
# In terminal: set HF_TOKEN=hf_your_token_here   (Windows)
#              export HF_TOKEN=hf_your_token_here (Mac/Linux)
HF_TOKEN = os.getenv("HF_TOKEN", "")

# Model to use for slide planning
# Options:
#   "meta-llama/Meta-Llama-3-8B-Instruct"   ← best quality (needs license approval)
#   "HuggingFaceH4/zephyr-7b-beta"           ← no approval needed, good quality
#   "Qwen/Qwen2-7B-Instruct"                 ← no approval needed, great at JSON
HF_MODEL = "meta-llama/Meta-Llama-3-8B-Instruct"

# ─────────────────────────────────────────────
# YOUR INPUT TEXT
# ─────────────────────────────────────────────

# Option A: Write text directly here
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

# Option B: Load from a text file (set path or None to use INPUT_TEXT above)
INPUT_FILE = None  # e.g. "my_report.txt"

# ─────────────────────────────────────────────
# PRESENTATION STRUCTURE SETTINGS
# ─────────────────────────────────────────────

# How many slides to generate (AI will try to match this)
NUM_SLIDES = 5

# What types of slides to include
# Options: "bullets", "chart", "mixed" (AI decides)
SLIDE_PREFERENCE = "mixed"

# Language for the presentation
LANGUAGE = "English"

# ─────────────────────────────────────────────
# OUTPUT SETTINGS
# ─────────────────────────────────────────────

# Where to save the final presentation
OUTPUT_PATH = "output_presentation.pptx"

# Optional: path to a .pptx file to copy style from
# If set, colors/fonts from this file's theme will be used
# Set to None to use the style defined in style.py
TEMPLATE_PATH = None  # e.g. "my_company_template.pptx"