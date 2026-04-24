#!/usr/bin/env python3
"""
============================================================
COMPLETE EXAMPLE - PPTX Skill Package Demo
============================================================

This script demonstrates the complete workflow:
1. Create slides using the schema
2. Apply themes
3. Render to HTML (optional preview)
4. Convert to PPTX
5. Validate layout

Run this script to generate a sample presentation.
"""

import sys
import os

# Add package to path
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from slide_schema import (
    Slide, SlideType, LayoutType, Background, BackgroundType,
    TitleBar, TextBlock, TextStyle, BulletList, BulletItem,
    KPIRow, KPICard, Deck
)
from theme_system import ThemeManager
from html_renderer import HTMLRenderer
from pptx_converter import PPTXConverter
from layout_algorithms import LayoutValidator


def create_sample_presentation():
    """Create a complete sample presentation"""
    
    print("=" * 60)
    print("PPTX SKILL PACKAGE - Complete Example")
    print("=" * 60)
    
    # --------------------------------------------------------
    # Step 1: Select and configure theme
    # --------------------------------------------------------
    print("\n[1] Loading Ocean theme...")
    theme = ThemeManager.get_theme("ocean", accent_variant="a")
    print(f"    Primary: {theme['colors'].get('primary_80')}")
    print(f"    Accent: {theme['colors'].get('accent')}")
    
    # --------------------------------------------------------
    # Step 2: Create slides
    # --------------------------------------------------------
    print("\n[2] Creating slides...")
    
    slides = []
    
    # Cover slide
    cover_slide = {
        "id": "cover",
        "slide_type": "cover",
        "layout": "centered",
        "background": {
            "type": "dark",
            "color": theme["colors"].get("primary_100", "#0D1525")
        },
        "content": [
            {
                "text": "Annual Report 2024",
                "style": {
                    "font_size": 40,
                    "font_weight": "bold",
                    "color": "#FFFFFF",
                    "text_align": "center"
                }
            },
            {
                "text": "Business Performance Overview",
                "style": {
                    "font_size": 18,
                    "color": "rgba(255,255,255,0.7)",
                    "text_align": "center"
                }
            },
            {
                "text": "John Smith · December 2024",
                "style": {
                    "font_size": 13,
                    "color": "rgba(255,255,255,0.5)",
                    "text_align": "center"
                }
            }
        ]
    }
    slides.append(cover_slide)
    print("    - Cover slide created")
    
    # TOC slide
    toc_slide = {
        "id": "toc",
        "slide_type": "toc",
        "layout": "list",
        "background": {"type": "surface"},
        "title_bar": {"title": "Contents", "style": "dark"},
        "content": [
            {
                "type": "bullet_list",
                "style": "accent_bar",
                "items": [
                    {"title": "Executive Summary"},
                    {"title": "Key Achievements"},
                    {"title": "Financial Highlights"},
                    {"title": "Future Outlook"}
                ]
            }
        ]
    }
    slides.append(toc_slide)
    print("    - TOC slide created")
    
    # KPI slide
    kpi_slide = {
        "id": "kpi_overview",
        "slide_type": "content",
        "layout": "grid",
        "background": {"type": "surface"},
        "title_bar": {"title": "Key Metrics", "style": "dark"},
        "content": [
            {
                "type": "kpi_row",
                "cards": [
                    {"value": "$24.8M", "label": "Annual Revenue"},
                    {"value": "+32%", "label": "YoY Growth"},
                    {"value": "86%", "label": "Customer Retention"}
                ]
            }
        ]
    }
    slides.append(kpi_slide)
    print("    - KPI slide created")
    
    # Content slide with bullets
    content_slide = {
        "id": "achievements",
        "slide_type": "content",
        "layout": "list",
        "background": {"type": "light"},
        "title_bar": {"title": "Key Achievements", "style": "dark"},
        "content": [
            {
                "type": "bullet_list",
                "style": "accent_bar",
                "items": [
                    {"title": "Revenue Growth", "description": "Increased by 32% year-over-year"},
                    {"title": "Market Expansion", "description": "Successfully entered 5 new regional markets"},
                    {"title": "Team Growth", "description": "Hired 150+ new employees across departments"},
                    {"title": "Product Innovation", "description": "Launched 3 major product features"}
                ]
            }
        ]
    }
    slides.append(content_slide)
    print("    - Content slide created")
    
    # Closing slide
    closing_slide = {
        "id": "closing",
        "slide_type": "closing",
        "layout": "centered",
        "background": {
            "type": "dark",
            "color": theme["colors"].get("primary_100", "#0D1525")
        },
        "content": [
            {
                "text": "Thank You",
                "style": {
                    "font_size": 48,
                    "font_weight": "bold",
                    "color": "#FFFFFF",
                    "text_align": "center"
                }
            },
            {
                "text": "Questions & Discussion",
                "style": {
                    "font_size": 16,
                    "color": "rgba(255,255,255,0.6)",
                    "text_align": "center"
                }
            }
        ]
    }
    slides.append(closing_slide)
    print("    - Closing slide created")
    
    # --------------------------------------------------------
    # Step 3: Create deck
    # --------------------------------------------------------
    print("\n[3] Assembling deck...")
    deck = {
        "title": "Annual Report 2024",
        "theme": "ocean",
        "theme_colors": theme["colors"],
        "slides": slides
    }
    
    # --------------------------------------------------------
    # Step 4: Validate layout
    # --------------------------------------------------------
    print("\n[4] Validating layout...")
    validation = LayoutValidator.validate_deck(deck)
    print(f"    Total slides: {validation['total_slides']}")
    print(f"    Warnings: {validation['total_warnings']}")
    print(f"    Errors: {validation['total_errors']}")
    print(f"    Valid: {validation['is_valid']}")
    
    # --------------------------------------------------------
    # Step 5: Render HTML (optional)
    # --------------------------------------------------------
    print("\n[5] Rendering HTML preview...")
    renderer = HTMLRenderer(theme)
    
    # Save HTML files
    html_dir = os.path.join(os.path.dirname(__file__), "html_preview")
    os.makedirs(html_dir, exist_ok=True)
    
    for i, slide in enumerate(slides):
        html = renderer.render_slide(slide)
        html_path = os.path.join(html_dir, f"slide_{i:02d}.html")
        with open(html_path, 'w', encoding='utf-8') as f:
            f.write(html)
    print(f"    HTML files saved to: {html_dir}")
    
    # --------------------------------------------------------
    # Step 6: Convert to PPTX
    # --------------------------------------------------------
    print("\n[6] Converting to PPTX...")
    converter = PPTXConverter(theme)
    converter.convert_deck(deck)
    
    output_path = os.path.join(os.path.dirname(__file__), "sample_output.pptx")
    converter.save(output_path)
    print(f"    PPTX saved to: {output_path}")
    
    # --------------------------------------------------------
    # Summary
    # --------------------------------------------------------
    print("\n" + "=" * 60)
    print("SUMMARY")
    print("=" * 60)
    print(f"Theme: Ocean")
    print(f"Slides: {len(slides)}")
    print(f"Output: {output_path}")
    print("\nSlide sequence:")
    for i, slide in enumerate(slides, 1):
        slide_type = slide.get("slide_type", "content")
        bg_type = slide.get("background", {}).get("type", "light")
        print(f"  {i}. {slide_type.upper():12} | Background: {bg_type}")
    
    print("\n" + "=" * 60)
    print("✅ Presentation generated successfully!")
    print("=" * 60)
    
    return output_path


if __name__ == "__main__":
    create_sample_presentation()
