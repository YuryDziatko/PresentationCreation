"""
ai_planner.py
=============
Sends your text to the HuggingFace AI model
and gets back a structured slide plan as JSON.
"""

import json
import re
from huggingface_hub import InferenceClient
import config


def ask_ai_to_plan(text: str) -> dict:
    """Send text to HuggingFace model and get structured slide plan as JSON."""

    client = InferenceClient(api_key=config.HF_TOKEN)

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
- Generate exactly {config.NUM_SLIDES} slides
- Slide preference: {config.SLIDE_PREFERENCE} (mixed = AI decides which slides get charts)
- bullets: 3-5 short points per slide
- Use numbers from the text for charts when possible
- Language: {config.LANGUAGE}

Text to convert:
{text}

JSON:"""

    print(f"⏳ Asking AI ({config.HF_MODEL}) to plan the presentation...")

    response = client.chat.completions.create(
        model=config.HF_MODEL,
        messages=[{"role": "user", "content": prompt}],
        max_tokens=1500,
        temperature=0.3,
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


def load_input_text() -> str:
    """Load text from file if specified, otherwise use INPUT_TEXT from config."""
    if config.INPUT_FILE:
        try:
            with open(config.INPUT_FILE, "r", encoding="utf-8") as f:
                text = f.read()
                print(f"✅ Loaded text from {config.INPUT_FILE}")
                return text
        except FileNotFoundError:
            print(f"⚠️  File '{config.INPUT_FILE}' not found, using INPUT_TEXT from config.py")

    return config.INPUT_TEXT