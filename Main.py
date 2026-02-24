"""
main.py
=======
Run this file to generate your presentation.
Edit config.py and style.py before running.

Usage:
    python main.py
"""

import json
from ai_planner import ask_ai_to_plan, load_input_text
from builder import build_presentation
import config


if __name__ == "__main__":
    print("=" * 50)
    print("  Presentation Generator — HuggingFace + pptx")
    print("=" * 50)
    print(f"  Model:    {config.HF_MODEL}")
    print(f"  Slides:   {config.NUM_SLIDES}")
    print(f"  Language: {config.LANGUAGE}")
    print(f"  Output:   {config.OUTPUT_PATH}")
    print("=" * 50)

    # Step 1: Load text
    text = load_input_text()

    # Step 2: AI planning
    slide_plan = ask_ai_to_plan(text)

    # Show the plan
    print("\n📋 AI Slide Plan:")
    print(json.dumps(slide_plan, indent=2))

    # Step 3: Build PPTX
    print("\n🔨 Building presentation...")
    prs = build_presentation(slide_plan)

    # Step 4: Save
    prs.save(config.OUTPUT_PATH)
    print(f"\n🎉 Done! Saved to: {config.OUTPUT_PATH}")