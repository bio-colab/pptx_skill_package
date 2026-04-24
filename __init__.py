"""
============================================================
PPTX SKILL PACKAGE
============================================================

A production-ready Python package for generating professional
PowerPoint presentations from structured JSON content.

Features:
- 15 preset themes with complete color scales
- JSON schema for slide definitions
- HTML preview rendering
- PPTX conversion with python-pptx
- Layout algorithms for text scaling and positioning
- System prompt for LLM integration

Author: Custom PPTX Skill Package
Version: 1.0.0
"""

from .slide_schema import (
    SlideType,
    LayoutType,
    BackgroundType,
    CardStyle,
    TextStyle,
    TextBlock,
    BulletItem,
    BulletList,
    KPICard,
    KPIRow,
    ImageAsset,
    Card,
    Column,
    TitleBar,
    Background,
    Slide,
    Deck,
    SlideFactory
)

from .theme_system import (
    ThemeManager,
    THEMES,
    generate_color_scale,
    hex_to_hsl,
    hsl_to_hex
)

from .html_renderer import (
    HTMLRenderer,
    render_slide_to_html,
    render_deck_to_html_files
)

from .pptx_converter import (
    PPTXConverter,
    convert_deck_to_pptx,
    convert_slides_to_pptx
)

from .layout_algorithms import (
    WhiteSpaceCalculator,
    TextAutoScaler,
    ImageAnchoring,
    ContentDensityAnalyzer,
    LayoutValidator
)

from .skill_definition import (
    SKILL_METADATA,
    SYSTEM_PROMPT,
    FUNCTION_DEFINITION,
    ORCHESTRATION_PROMPT
)


__version__ = "1.0.0"
__all__ = [
    # Slide Schema
    "SlideType",
    "LayoutType", 
    "BackgroundType",
    "CardStyle",
    "TextStyle",
    "TextBlock",
    "BulletItem",
    "BulletList",
    "KPICard",
    "KPIRow",
    "ImageAsset",
    "Card",
    "Column",
    "TitleBar",
    "Background",
    "Slide",
    "Deck",
    "SlideFactory",
    
    # Theme System
    "ThemeManager",
    "THEMES",
    "generate_color_scale",
    
    # HTML Renderer
    "HTMLRenderer",
    "render_slide_to_html",
    "render_deck_to_html_files",
    
    # PPTX Converter
    "PPTXConverter",
    "convert_deck_to_pptx",
    "convert_slides_to_pptx",
    
    # Layout Algorithms
    "WhiteSpaceCalculator",
    "TextAutoScaler",
    "ImageAnchoring",
    "ContentDensityAnalyzer",
    "LayoutValidator",
    
    # Skill Definition
    "SKILL_METADATA",
    "SYSTEM_PROMPT",
    "FUNCTION_DEFINITION",
    "ORCHESTRATION_PROMPT"
]


def create_presentation(
    title: str,
    theme: str = "ocean",
    slides: list = None
) -> "PPTXConverter":
    """
    Quick-start function to create a presentation.
    
    Args:
        title: Presentation title
        theme: Theme name (default: "ocean")
        slides: List of slide definitions
    
    Returns:
        PPTXConverter instance ready to save
    
    Example:
        >>> from pptx_skill_package import create_presentation
        >>> converter = create_presentation(
        ...     title="My Presentation",
        ...     theme="ocean",
        ...     slides=[...]
        ... )
        >>> converter.save("output.pptx")
    """
    theme_config = ThemeManager.get_theme(theme)
    converter = PPTXConverter(theme_config)
    
    if slides:
        deck = {"title": title, "slides": slides}
        converter.convert_deck(deck)
    
    return converter
