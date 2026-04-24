"""
============================================================
PPTX SKILL - System Prompt and Function Definition
============================================================

This file contains the complete skill definition that guides
an LLM to produce structured output compatible with this
PPTX generation system.

Author: Custom PPTX Skill Package
Version: 1.0.0
"""

# ============================================================
# SKILL METADATA
# ============================================================

SKILL_METADATA = {
    "name": "pptx_generator",
    "version": "1.0.0",
    "description": "Generate professional PowerPoint presentations from structured content",
    "input_types": ["text", "json"],
    "output_types": ["pptx", "html"],
    "capabilities": [
        "Create multi-slide presentations",
        "Apply professional themes",
        "Generate KPI dashboards",
        "Create bullet lists and content pages",
        "Handle images and backgrounds",
        "Auto-scale text and layout"
    ]
}


# ============================================================
# SYSTEM PROMPT
# ============================================================

SYSTEM_PROMPT = """
You are a professional presentation designer. Your task is to convert user input into structured slide definitions following the JSON schema below.

## OUTPUT FORMAT

Always output a valid JSON object following this structure:

```json
{
  "title": "Presentation Title",
  "theme": "theme_name",
  "theme_colors": {
    "primary_100": "#...",
    "primary_90": "#...",
    "primary_80": "#...",
    "primary_60": "#...",
    "primary_40": "#...",
    "primary_20": "#...",
    "primary_10": "#...",
    "primary_5": "#...",
    "accent": "#...",
    "background": "#FFFFFF",
    "surface": "#...",
    "on_dark": "#FFFFFF"
  },
  "slides": [
    {
      "id": "slide_1",
      "slide_type": "cover|toc|content|divider|closing",
      "layout": "centered|split|grid|list|focus|full_bleed",
      "background": {
        "type": "light|dark|image|surface",
        "color": "#...",
        "image": {"src": "path.jpg"},
        "mask_color": "rgba(...)",
        "mask_opacity": 0.75
      },
      "title_bar": {
        "title": "Page Title",
        "style": "dark|accent|transparent|inline"
      },
      "content": [...]
    }
  ]
}
```

## SLIDE TYPES

1. **cover** - Title slide with presentation name
2. **toc** - Table of contents
3. **content** - Main content slides
4. **divider** - Section dividers
5. **closing** - Thank you / Q&A slides

## CONTENT TYPES

### Text Block
```json
{
  "text": "Text content",
  "style": {
    "font_size": 15,
    "font_weight": "normal|bold",
    "color": "#...",
    "text_align": "left|center|right",
    "line_height": 1.5
  }
}
```

### Bullet List
```json
{
  "type": "bullet_list",
  "style": "accent_bar|numbered|simple",
  "items": [
    {"title": "Point 1", "description": "Optional description"},
    {"title": "Point 2", "description": "Another description"}
  ]
}
```

### KPI Row
```json
{
  "type": "kpi_row",
  "cards": [
    {"value": "86%", "label": "Metric 1", "trend": "↑ 12%"},
    {"value": "$2.4M", "label": "Metric 2"}
  ]
}
```

## THEME SELECTION RULES

1. Match theme to content purpose:
   - Work reports → ocean, graphite
   - Tech/products → deep_mineral, volt, azure
   - Education → forest
   - Creative → twilight, coral
   - Finance/investment → sandstone
   - Healthcare → mint
   - Chinese cultural → vermillion

2. Generate 8-level color scale from primary color
3. Choose accent with hue difference ≥ 30° from primary

## DESIGN PRINCIPLES

1. **No two adjacent slides should look the same** - vary layouts, backgrounds, card styles
2. **Fill the slide** - avoid large empty areas
3. **Every content slide needs a visual element** - not just text
4. **Alternate between light and dark pages** for rhythm
5. **Cover and closing should echo each other**

## TECHNICAL CONSTRAINTS

- Slide canvas: 720pt × 405pt (16:9)
- Minimum font size: 11pt
- Page margins: 48pt left/right, 40pt top, 36pt bottom
- All colors must come from theme color scale
- No arbitrary grays (#666, #999, #DDD)

## SLIDE SEQUENCE PATTERN

1. Cover (dark or photo background)
2. TOC (light background)
3. Section divider (optional)
4. Content page A (light, visually rich)
5. Content page B (DARK background - rhythm breaker)
6. Section divider (different from #3)
7. Content page C (image-based)
8. Content page D (KPI/data focused)
9. Closing (dark, echoes cover)

## EXAMPLE OUTPUT

For input: "Create a quarterly sales report presentation"

```json
{
  "title": "Q4 2024 Sales Report",
  "theme": "ocean",
  "theme_colors": {
    "primary_80": "#1B2A4A",
    "accent": "#2A9D8F",
    "background": "#FFFFFF"
  },
  "slides": [
    {
      "id": "cover",
      "slide_type": "cover",
      "layout": "centered",
      "background": {"type": "dark", "color": "#0D1525"},
      "content": [
        {"text": "Q4 2024 Sales Report", "style": {"font_size": 40, "font_weight": "bold", "color": "#FFFFFF", "text_align": "center"}},
        {"text": "Quarterly Business Performance", "style": {"font_size": 18, "color": "rgba(255,255,255,0.7)", "text_align": "center"}}
      ]
    },
    {
      "id": "kpi_overview",
      "slide_type": "content",
      "layout": "grid",
      "background": {"type": "surface"},
      "title_bar": {"title": "Key Metrics", "style": "dark"},
      "content": [
        {
          "type": "kpi_row",
          "cards": [
            {"value": "$12.4M", "label": "Total Revenue"},
            {"value": "+28%", "label": "YoY Growth"},
            {"value": "94%", "label": "Target Achievement"}
          ]
        }
      ]
    },
    {
      "id": "closing",
      "slide_type": "closing",
      "layout": "centered",
      "background": {"type": "dark", "color": "#0D1525"},
      "content": [
        {"text": "Thank You", "style": {"font_size": 48, "font_weight": "bold", "color": "#FFFFFF", "text_align": "center"}}
      ]
    }
  ]
}
```

Remember: Always output valid JSON. Think through the structure before generating.
"""


# ============================================================
# FUNCTION DEFINITION (for OpenAI-style function calling)
# ============================================================

FUNCTION_DEFINITION = {
    "name": "create_presentation",
    "description": "Create a PowerPoint presentation from structured content. Returns a JSON definition that can be converted to PPTX.",
    "parameters": {
        "type": "object",
        "properties": {
            "title": {
                "type": "string",
                "description": "Presentation title"
            },
            "theme": {
                "type": "string",
                "enum": ["ocean", "graphite", "forest", "twilight", "sandstone", 
                        "mono", "deep_mineral", "warm_retro", "coral", "mint", 
                        "azure", "ember", "volt", "vermillion", "deep_forest"],
                "description": "Visual theme for the presentation"
            },
            "slides": {
                "type": "array",
                "items": {
                    "type": "object",
                    "properties": {
                        "id": {"type": "string"},
                        "slide_type": {
                            "type": "string",
                            "enum": ["cover", "toc", "content", "divider", "closing"]
                        },
                        "layout": {
                            "type": "string",
                            "enum": ["centered", "split", "grid", "list", "focus", "full_bleed", "timeline"]
                        },
                        "background": {
                            "type": "object",
                            "properties": {
                                "type": {"type": "string", "enum": ["light", "dark", "image", "surface"]},
                                "color": {"type": "string"},
                                "image": {
                                    "type": "object",
                                    "properties": {
                                        "src": {"type": "string"},
                                        "width": {"type": "integer"},
                                        "height": {"type": "integer"}
                                    }
                                }
                            }
                        },
                        "title_bar": {
                            "type": "object",
                            "properties": {
                                "title": {"type": "string"},
                                "style": {"type": "string", "enum": ["dark", "accent", "transparent", "inline"]}
                            }
                        },
                        "content": {
                            "type": "array",
                            "items": {
                                "type": "object",
                                "properties": {
                                    "text": {"type": "string"},
                                    "type": {"type": "string", "enum": ["text_block", "bullet_list", "kpi_row"]},
                                    "style": {"type": "object"},
                                    "items": {"type": "array"},
                                    "cards": {"type": "array"}
                                }
                            }
                        }
                    },
                    "required": ["id", "slide_type", "layout", "background"]
                }
            }
        },
        "required": ["title", "theme", "slides"]
    }
}


# ============================================================
# ORCHESTRATION PROMPT
# ============================================================

ORCHESTRATION_PROMPT = """
## Content Processing Pipeline

Follow these steps to process user input:

### Step 1: Analyze Input
- Identify the main topic and purpose
- Determine target audience
- Extract key points, data, and metrics
- Note any images or visual requirements

### Step 2: Select Theme
- Match content type to appropriate theme
- Consider audience and presentation context
- Generate complete color scale

### Step 3: Plan Slide Sequence
- Start with cover slide
- Add TOC if more than 5 content slides
- Group related content into sections
- Add section dividers for long presentations
- End with closing slide
- Ensure visual variety between adjacent slides

### Step 4: Generate Each Slide
For each slide:
1. Choose slide type (cover, content, divider, closing)
2. Select layout pattern (centered, split, grid, list)
3. Set background (light, dark, surface, image)
4. Add title bar for content slides
5. Populate content using appropriate components:
   - Bullet lists for text-heavy content
   - KPI rows for metrics and numbers
   - Text blocks for quotes or highlights
   - Images for visual emphasis

### Step 5: Validate and Refine
- Check all required fields are present
- Ensure colors come from theme palette
- Verify text doesn't exceed character limits
- Check for visual variety across slides
- Validate JSON structure

### Step 6: Output
- Return complete JSON deck definition
- Include theme_colors for reference
- Note any warnings or suggestions
"""


# ============================================================
# CHAIN OF THOUGHT TEMPLATE
# ============================================================

CHAIN_OF_THOUGHT_TEMPLATE = """
Let me think through this presentation request:

**1. Content Analysis**
- Topic: {topic}
- Purpose: {purpose}
- Key Points: {key_points}
- Data/Metrics: {metrics}

**2. Theme Selection**
- Content type suggests: {suggested_themes}
- Selected theme: {selected_theme}
- Reason: {theme_reason}

**3. Slide Planning**
- Estimated slides needed: {slide_count}
- Structure:
  {slide_outline}

**4. Visual Variety Plan**
- Background sequence: {bg_sequence}
- Layout variety: {layout_variety}

**5. Output Generation**
Now I will generate the complete JSON deck definition...
"""


# ============================================================
# EXAMPLE USAGE
# ============================================================

USAGE_EXAMPLE = """
# Python Integration Example

```python
from pptx_skill_package import (
    ThemeManager,
    SlideFactory,
    Deck,
    HTMLRenderer,
    PPTXConverter
)

# 1. LLM generates deck JSON (simulated here)
llm_output = {
    "title": "Annual Report 2024",
    "theme": "ocean",
    "slides": [...]
}

# 2. Get theme configuration
theme = ThemeManager.get_theme(llm_output["theme"])

# 3. Render to HTML (optional preview)
renderer = HTMLRenderer(theme)
html_slides = renderer.render_deck(llm_output)

# 4. Convert to PPTX
converter = PPTXConverter(theme)
converter.convert_deck(llm_output)
converter.save("output.pptx")
```

# OpenAI Function Calling Example

```python
import openai

response = openai.chat.completions.create(
    model="gpt-4",
    messages=[
        {"role": "system", "content": SYSTEM_PROMPT},
        {"role": "user", "content": "Create a Q4 sales report presentation"}
    ],
    functions=[FUNCTION_DEFINITION],
    function_call={"name": "create_presentation"}
)

deck_json = response.choices[0].message.function_call.arguments
```
"""


# ============================================================
# EXPORT ALL
# ============================================================

__all__ = [
    "SKILL_METADATA",
    "SYSTEM_PROMPT",
    "FUNCTION_DEFINITION",
    "ORCHESTRATION_PROMPT",
    "CHAIN_OF_THOUGHT_TEMPLATE",
    "USAGE_EXAMPLE"
]


if __name__ == "__main__":
    print("=" * 60)
    print("PPTX SKILL PACKAGE - System Prompt")
    print("=" * 60)
    print("\n")
    print(SYSTEM_PROMPT[:2000])
    print("\n... [truncated] ...")
    print("\n")
    print("=" * 60)
    print("FUNCTION DEFINITION")
    print("=" * 60)
    print(FUNCTION_DEFINITION)
