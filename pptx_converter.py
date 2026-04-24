"""
============================================================
PPTX CONVERTER - HTML/JSON to PowerPoint Conversion
============================================================

This module converts slide definitions to PPTX format
using python-pptx library.

KEY FEATURES:
- Direct JSON-to-PPTX conversion
- Style mapping from CSS to PPTX shapes
- Text auto-scaling and positioning
- Image anchoring and sizing

Author: Custom PPTX Skill Package
Version: 1.0.0
"""

from pptx import Presentation
from pptx.util import Pt, Inches, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn
from pptx.oxml import parse_xml
from typing import Dict, List, Optional, Tuple, Any
import os
import re


# ============================================================
# CONSTANTS
# ============================================================

# Slide dimensions in EMUs (English Metric Units)
# 16:9 aspect ratio
SLIDE_WIDTH_EMU = 12192000  # 10 inches * 914400
SLIDE_HEIGHT_EMU = 6858000  # 5.625 inches * 914400

# Conversion factors
PT_TO_EMU = 12700  # 1 pt = 12700 EMU
INCH_TO_EMU = 914400

# Page margins in pt
MARGIN_LEFT = 48
MARGIN_RIGHT = 48
MARGIN_TOP = 40
MARGIN_BOTTOM = 36
CONTENT_WIDTH = SLIDE_WIDTH_EMU // PT_TO_EMU - MARGIN_LEFT - MARGIN_RIGHT


# ============================================================
# STYLE MAPPING UTILITIES
# ============================================================

def hex_to_rgb(hex_color: str) -> Tuple[int, int, int]:
    """Convert hex color to RGB tuple"""
    hex_color = hex_color.lstrip('#')
    if hex_color.startswith('rgba') or hex_color.startswith('rgb'):
        # Parse rgba(255,255,255,0.7) format
        match = re.search(r'rgba?\((\d+),\s*(\d+),\s*(\d+)', hex_color)
        if match:
            return int(match.group(1)), int(match.group(2)), int(match.group(3))
    return int(hex_color[0:2], 16), int(hex_color[2:4], 16), int(hex_color[4:6], 16)


def pt_to_emu(pt: float) -> int:
    """Convert points to EMUs"""
    return int(pt * PT_TO_EMU)


def parse_rgba(color_str: str) -> Tuple[int, int, int, float]:
    """Parse rgba string to (r, g, b, a)"""
    if color_str.startswith('rgba'):
        match = re.search(r'rgba\((\d+),\s*(\d+),\s*(\d+),\s*([\d.]+)\)', color_str)
        if match:
            return int(match.group(1)), int(match.group(2)), int(match.group(3)), float(match.group(4))
    elif color_str.startswith('rgb'):
        match = re.search(r'rgb\((\d+),\s*(\d+),\s*(\d+)\)', color_str)
        if match:
            return int(match.group(1)), int(match.group(2)), int(match.group(3)), 1.0
    elif color_str.startswith('#'):
        r, g, b = hex_to_rgb(color_str)
        return r, g, b, 1.0
    
    return 0, 0, 0, 1.0  # Default black


def calculate_text_width(text: str, font_size: int, font_name: str = "Microsoft YaHei") -> int:
    """
    Estimate text width in pt.
    This is an approximation - actual width depends on font metrics.
    
    Rules:
    - CJK characters: ~font_size width
    - Latin characters: ~font_size * 0.5 width
    - Numbers: ~font_size * 0.6 width
    """
    width = 0
    for char in text:
        if '\u4e00' <= char <= '\u9fff':  # CJK
            width += font_size
        elif char.isdigit():
            width += font_size * 0.6
        elif char.isalpha():
            width += font_size * 0.5
        else:
            width += font_size * 0.4
    
    return int(width)


def auto_scale_font(text: str, max_width_pt: int, initial_size: int, min_size: int = 11) -> int:
    """
    Auto-scale font size to fit text in available width.
    
    Args:
        text: Text content
        max_width_pt: Maximum available width in points
        initial_size: Starting font size in points
        min_size: Minimum allowed font size
    
    Returns:
        Optimal font size
    """
    font_size = initial_size
    
    while font_size >= min_size:
        estimated_width = calculate_text_width(text, font_size)
        if estimated_width <= max_width_pt:
            return font_size
        font_size -= 1
    
    return min_size


# ============================================================
# PPTX CONVERTER CLASS
# ============================================================

class PPTXConverter:
    """Converts slide definitions to PPTX format"""
    
    def __init__(self, theme: Dict = None):
        """
        Initialize converter.
        
        Args:
            theme: Theme configuration from ThemeManager
        """
        self.theme = theme or {}
        self.colors = theme.get("colors", {}) if theme else {}
        self.fonts = theme.get("fonts", {}) if theme else {}
        
        # Create presentation
        self.prs = Presentation()
        self.prs.slide_width = SLIDE_WIDTH_EMU
        self.prs.slide_height = SLIDE_HEIGHT_EMU
    
    def get_color(self, key: str, default: str = "#000000") -> RGBColor:
        """Get color from theme as RGBColor"""
        hex_color = self.colors.get(key, default)
        r, g, b = hex_to_rgb(hex_color)
        return RGBColor(r, g, b)
    
    def get_font(self, key: str = "cjk_body") -> str:
        """Get font family from theme"""
        return self.fonts.get(key, "Microsoft YaHei")
    
    # --------------------------------------------------------
    # MAIN CONVERSION METHODS
    # --------------------------------------------------------
    
    def convert_slide(self, slide: Dict) -> None:
        """
        Convert a single slide and add to presentation.
        
        Args:
            slide: Slide dict from slide_schema.Slide.to_dict()
        """
        slide_type = slide.get("slide_type", "content")
        
        # Get blank slide layout
        blank_layout = self.prs.slide_layouts[6]  # Blank layout
        pptx_slide = self.prs.slides.add_slide(blank_layout)
        
        # Add background
        self._add_background(pptx_slide, slide.get("background", {}))
        
        # Route to specific converter
        if slide_type == "cover":
            self._convert_cover_slide(pptx_slide, slide)
        elif slide_type == "toc":
            self._convert_content_slide(pptx_slide, slide)
        elif slide_type == "divider":
            self._convert_cover_slide(pptx_slide, slide)
        elif slide_type == "closing":
            self._convert_cover_slide(pptx_slide, slide)
        else:
            self._convert_content_slide(pptx_slide, slide)
    
    def convert_deck(self, deck: Dict) -> None:
        """
        Convert all slides in a deck.
        
        Args:
            deck: Deck dict from slide_schema.Deck.to_dict()
        """
        # Update theme if provided in deck
        if "theme_colors" in deck:
            self.colors = deck["theme_colors"]
        
        for slide in deck.get("slides", []):
            self.convert_slide(slide)
    
    def save(self, filepath: str) -> None:
        """Save presentation to file"""
        self.prs.save(filepath)
    
    # --------------------------------------------------------
    # SLIDE TYPE CONVERTERS
    # --------------------------------------------------------
    
    def _convert_cover_slide(self, slide, slide_def: Dict) -> None:
        """Convert cover/divider/closing slide"""
        content = slide_def.get("content", [])
        
        # Calculate content area (centered)
        content_width = SLIDE_WIDTH_EMU - pt_to_emu(MARGIN_LEFT + MARGIN_RIGHT)
        content_height = SLIDE_HEIGHT_EMU - pt_to_emu(MARGIN_TOP + MARGIN_BOTTOM)
        
        # Stack content vertically centered
        y_offset = pt_to_emu(MARGIN_TOP)
        items_height = 0
        
        # First pass: calculate total height
        for item in content:
            style = item.get("style", {})
            font_size = style.get("font_size", 15)
            items_height += pt_to_emu(font_size * style.get("line_height", 1.5) * 1.2)
        
        # Center vertically
        y_offset = (SLIDE_HEIGHT_EMU - items_height) // 2
        
        # Second pass: add text boxes
        for item in content:
            text = item.get("text", "")
            style = item.get("style", {})
            
            font_size = style.get("font_size", 15)
            font_weight = style.get("font_weight", "normal")
            color = style.get("color", "#FFFFFF")
            text_align = style.get("text_align", "center")
            
            # Create text box
            left = pt_to_emu(MARGIN_LEFT)
            top = y_offset
            width = content_width
            height = pt_to_emu(font_size * style.get("line_height", 1.5))
            
            text_box = slide.shapes.add_textbox(left, top, width, height)
            tf = text_box.text_frame
            tf.word_wrap = True
            
            # Set paragraph
            p = tf.paragraphs[0]
            p.alignment = self._get_alignment(text_align)
            
            run = p.add_run()
            run.text = text
            run.font.size = Pt(font_size)
            run.font.bold = (font_weight == "bold")
            
            # Set color
            r, g, b, a = parse_rgba(color)
            run.font.color.rgb = RGBColor(r, g, b)
            
            # Set font
            run.font.name = self.get_font("cjk_body")
            
            y_offset += height + pt_to_emu(8)  # Gap between items
    
    def _convert_content_slide(self, slide, slide_def: Dict) -> None:
        """Convert content slide"""
        title_bar = slide_def.get("title_bar")
        content = slide_def.get("content", [])
        columns = slide_def.get("columns", [])
        
        y_offset = pt_to_emu(MARGIN_TOP)
        
        # Add title bar if present
        if title_bar:
            title_height = self._add_title_bar(slide, title_bar)
            y_offset += title_height
        
        # Add content
        if columns:
            self._add_columns(slide, columns, y_offset)
        else:
            self._add_content(slide, content, y_offset)
    
    # --------------------------------------------------------
    # COMPONENT ADDERS
    # --------------------------------------------------------
    
    def _add_background(self, slide, bg: Dict) -> None:
        """Add background to slide"""
        bg_type = bg.get("type", "light")
        
        if bg_type == "dark":
            color = bg.get("color", self.colors.get("primary_100", "#0D1525"))
            self._set_slide_background_color(slide, color)
        
        elif bg_type == "image":
            img = bg.get("image", {})
            src = img.get("src", "")
            if src and os.path.exists(src):
                self._set_slide_background_image(slide, src)
                # Note: Mask overlay would be added as a shape
        
        elif bg_type == "surface":
            color = self.colors.get("surface", "#F0F4F8")
            self._set_slide_background_color(slide, color)
        
        else:  # light
            color = self.colors.get("background", "#FFFFFF")
            self._set_slide_background_color(slide, color)
    
    def _set_slide_background_color(self, slide, hex_color: str) -> None:
        """Set slide background color"""
        r, g, b = hex_to_rgb(hex_color)
        fill = slide.background.fill
        fill.solid()
        fill.fore_color.rgb = RGBColor(r, g, b)
    
    def _set_slide_background_image(self, slide, image_path: str) -> None:
        """Set slide background image"""
        fill = slide.background.fill
        fill.picture()
        fill.picture_path = image_path
    
    def _add_title_bar(self, slide, title_bar: Dict) -> int:
        """
        Add title bar to slide.
        
        Returns:
            Height of title bar in EMU
        """
        title = title_bar.get("title", "")
        style = title_bar.get("style", "dark")
        
        bar_height = pt_to_emu(56)
        
        if style == "transparent":
            # Just add text with underline
            left = pt_to_emu(MARGIN_LEFT)
            top = pt_to_emu(MARGIN_TOP)
            width = pt_to_emu(CONTENT_WIDTH)
            height = pt_to_emu(40)
            
            text_box = slide.shapes.add_textbox(left, top, width, height)
            tf = text_box.text_frame
            p = tf.paragraphs[0]
            
            run = p.add_run()
            run.text = title
            run.font.size = Pt(28)
            run.font.bold = True
            run.font.color.rgb = self.get_color("primary_80")
            run.font.name = self.get_font("cjk_title")
            
            return pt_to_emu(52)  # Include padding
        
        elif style == "inline":
            return 0  # No title bar
        
        # Dark or accent title bar
        if style == "accent":
            bg_color = self.colors.get("accent", "#2A9D8F")
        else:
            bg_color = self.colors.get("primary_90", "#122040")
        
        # Add rectangle shape
        left = 0
        top = 0
        width = SLIDE_WIDTH_EMU
        height = bar_height
        
        shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, width, height)
        shape.fill.solid()
        r, g, b = hex_to_rgb(bg_color)
        shape.fill.fore_color.rgb = RGBColor(r, g, b)
        shape.line.fill.background()  # No border
        
        # Add title text
        text_left = pt_to_emu(MARGIN_LEFT)
        text_top = pt_to_emu(16)  # Vertically center in 56pt bar
        text_width = pt_to_emu(CONTENT_WIDTH)
        text_height = pt_to_emu(24)
        
        text_box = slide.shapes.add_textbox(text_left, text_top, text_width, text_height)
        tf = text_box.text_frame
        p = tf.paragraphs[0]
        
        run = p.add_run()
        run.text = title
        run.font.size = Pt(22)
        run.font.bold = True
        run.font.color.rgb = RGBColor(255, 255, 255)  # White
        run.font.name = self.get_font("cjk_title")
        
        return bar_height
    
    def _add_content(self, slide, content: List, y_offset: int) -> None:
        """Add content items to slide"""
        if not content:
            return
        
        for item in content:
            item_type = item.get("type", "text_block")
            
            if item_type == "bullet_list":
                y_offset = self._add_bullet_list(slide, item, y_offset)
            elif item_type == "kpi_row":
                y_offset = self._add_kpi_row(slide, item, y_offset)
            else:
                y_offset = self._add_text_block(slide, item, y_offset)
    
    def _add_columns(self, slide, columns: List, y_offset: int) -> None:
        """Add multi-column layout"""
        # Calculate column widths
        available_width = SLIDE_WIDTH_EMU - pt_to_emu(MARGIN_LEFT + MARGIN_RIGHT)
        
        x_offset = pt_to_emu(MARGIN_LEFT)
        
        for col in columns:
            width_pct = col.get("width_percent", 50)
            col_width = int(available_width * width_pct / 100)
            
            # Add column background if specified
            bg = col.get("background")
            if bg:
                shape = slide.shapes.add_shape(
                    MSO_SHAPE.RECTANGLE,
                    x_offset, y_offset,
                    col_width, SLIDE_HEIGHT_EMU - y_offset
                )
                r, g, b = hex_to_rgb(bg)
                shape.fill.solid()
                shape.fill.fore_color.rgb = RGBColor(r, g, b)
                shape.line.fill.background()
            
            # Add column content
            content = col.get("content", [])
            col_y = y_offset + pt_to_emu(20)
            
            for item in content:
                if isinstance(item, dict):
                    item_type = item.get("type", "text_block")
                    if item_type == "bullet_list":
                        col_y = self._add_bullet_list(slide, item, col_y, x_offset, col_width)
                    elif item_type == "kpi_row":
                        col_y = self._add_kpi_row(slide, item, col_y, x_offset, col_width)
                    else:
                        col_y = self._add_text_block(slide, item, col_y, x_offset, col_width)
            
            x_offset += col_width + pt_to_emu(16)  # Gap between columns
    
    def _add_text_block(self, slide, item: Dict, y_offset: int, x_offset: int = None, width: int = None) -> int:
        """Add text block and return new y_offset"""
        text = item.get("text", "")
        style = item.get("style", {})
        
        font_size = style.get("font_size", 15)
        font_weight = style.get("font_weight", "normal")
        color = style.get("color", self.colors.get("primary_80", "#1B2A4A"))
        text_align = style.get("text_align", "left")
        line_height = style.get("line_height", 1.5)
        
        # Position
        left = x_offset if x_offset else pt_to_emu(MARGIN_LEFT)
        top = y_offset
        w = width if width else pt_to_emu(CONTENT_WIDTH)
        
        # Estimate height
        num_lines = max(1, len(text) // 40 + 1)
        h = pt_to_emu(font_size * line_height * num_lines * 1.2)
        
        text_box = slide.shapes.add_textbox(left, top, w, h)
        tf = text_box.text_frame
        tf.word_wrap = True
        
        p = tf.paragraphs[0]
        p.alignment = self._get_alignment(text_align)
        
        run = p.add_run()
        run.text = text
        run.font.size = Pt(font_size)
        run.font.bold = (font_weight == "bold")
        
        r, g, b, a = parse_rgba(color)
        run.font.color.rgb = RGBColor(r, g, b)
        run.font.name = self.get_font("cjk_body")
        
        return y_offset + h + pt_to_emu(8)
    
    def _add_bullet_list(self, slide, bullet_list: Dict, y_offset: int, x_offset: int = None, width: int = None) -> int:
        """Add bullet list and return new y_offset"""
        items = bullet_list.get("items", [])
        style = bullet_list.get("style", "accent_bar")
        
        left = x_offset if x_offset else pt_to_emu(MARGIN_LEFT)
        content_w = width if width else pt_to_emu(CONTENT_WIDTH)
        
        item_height = pt_to_emu(48)  # Approximate height per item
        gap = pt_to_emu(12)
        
        for item in items:
            title = item.get("title", "")
            desc = item.get("description")
            
            if style == "accent_bar":
                # Add accent bar shape
                accent = self.colors.get("accent", "#2A9D8F")
                bar_width = pt_to_emu(3)
                bar_height = pt_to_emu(36) if desc else pt_to_emu(20)
                
                bar = slide.shapes.add_shape(
                    MSO_SHAPE.RECTANGLE,
                    left, y_offset + pt_to_emu(2),
                    bar_width, bar_height
                )
                r, g, b = hex_to_rgb(accent)
                bar.fill.solid()
                bar.fill.fore_color.rgb = RGBColor(r, g, b)
                bar.line.fill.background()
                
                # Add title
                title_box = slide.shapes.add_textbox(
                    left + pt_to_emu(15), y_offset,
                    content_w - pt_to_emu(15), pt_to_emu(24)
                )
                tf = title_box.text_frame
                p = tf.paragraphs[0]
                run = p.add_run()
                run.text = title
                run.font.size = Pt(15)
                run.font.bold = True
                run.font.color.rgb = self.get_color("primary_80")
                run.font.name = self.get_font("cjk_body")
                
                if desc:
                    # Add description
                    desc_box = slide.shapes.add_textbox(
                        left + pt_to_emu(15), y_offset + pt_to_emu(22),
                        content_w - pt_to_emu(15), pt_to_emu(24)
                    )
                    tf = desc_box.text_frame
                    p = tf.paragraphs[0]
                    run = p.add_run()
                    run.text = desc
                    run.font.size = Pt(15)
                    run.font.color.rgb = self.get_color("primary_60")
                    run.font.name = self.get_font("cjk_body")
                    
                    y_offset += item_height + gap
                else:
                    y_offset += pt_to_emu(28) + gap
            else:
                # Simple bullet
                text_box = slide.shapes.add_textbox(left, y_offset, content_w, item_height)
                tf = text_box.text_frame
                p = tf.paragraphs[0]
                run = p.add_run()
                run.text = f"• {title}"
                run.font.size = Pt(15)
                run.font.color.rgb = self.get_color("primary_80")
                run.font.name = self.get_font("cjk_body")
                
                y_offset += item_height
        
        return y_offset
    
    def _add_kpi_row(self, slide, kpi_row: Dict, y_offset: int, x_offset: int = None, width: int = None) -> int:
        """Add KPI row and return new y_offset"""
        cards = kpi_row.get("cards", [])
        
        if not cards:
            return y_offset
        
        left = x_offset if x_offset else pt_to_emu(MARGIN_LEFT)
        content_w = width if width else pt_to_emu(CONTENT_WIDTH)
        
        # Calculate card dimensions
        num_cards = len(cards)
        gap = pt_to_emu(16)
        total_gap = gap * (num_cards - 1)
        card_width = (content_w - total_gap) // num_cards
        card_height = pt_to_emu(100)
        
        x = left
        
        for card in cards:
            value = card.get("value", "")
            label = card.get("label", "")
            
            # Add card background
            card_shape = slide.shapes.add_shape(
                MSO_SHAPE.ROUNDED_RECTANGLE,
                x, y_offset,
                card_width, card_height
            )
            card_shape.fill.solid()
            r, g, b = hex_to_rgb(self.colors.get("surface_card", "#FFFFFF"))
            card_shape.fill.fore_color.rgb = RGBColor(r, g, b)
            card_shape.line.fill.background()
            
            # Add value text
            value_box = slide.shapes.add_textbox(
                x, y_offset + pt_to_emu(20),
                card_width, pt_to_emu(50)
            )
            tf = value_box.text_frame
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER
            run = p.add_run()
            run.text = value
            run.font.size = Pt(40)
            run.font.bold = True
            run.font.color.rgb = self.get_color("accent")
            run.font.name = self.get_font("cjk_body")
            
            # Add label text
            label_box = slide.shapes.add_textbox(
                x, y_offset + pt_to_emu(68),
                card_width, pt_to_emu(24)
            )
            tf = label_box.text_frame
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER
            run = p.add_run()
            run.text = label
            run.font.size = Pt(13)
            run.font.color.rgb = self.get_color("primary_40")
            run.font.name = self.get_font("cjk_body")
            
            x += card_width + gap
        
        return y_offset + card_height + pt_to_emu(16)
    
    # --------------------------------------------------------
    # UTILITY METHODS
    # --------------------------------------------------------
    
    def _get_alignment(self, text_align: str) -> PP_ALIGN:
        """Convert text align string to PP_ALIGN enum"""
        if text_align == "center":
            return PP_ALIGN.CENTER
        elif text_align == "right":
            return PP_ALIGN.RIGHT
        else:
            return PP_ALIGN.LEFT


# ============================================================
# CONVENIENCE FUNCTIONS
# ============================================================

def convert_deck_to_pptx(deck: Dict, output_path: str, theme: Dict = None) -> str:
    """
    Convert a deck to PPTX file.
    
    Args:
        deck: Deck dict from slide_schema.Deck.to_dict()
        output_path: Path to save the PPTX file
        theme: Optional theme configuration
    
    Returns:
        Path to saved file
    """
    converter = PPTXConverter(theme)
    converter.convert_deck(deck)
    converter.save(output_path)
    return output_path


def convert_slides_to_pptx(slides: List[Dict], output_path: str, theme: Dict = None) -> str:
    """
    Convert a list of slides to PPTX file.
    
    Args:
        slides: List of slide dicts
        output_path: Path to save the PPTX file
        theme: Optional theme configuration
    
    Returns:
        Path to saved file
    """
    deck = {"slides": slides}
    return convert_deck_to_pptx(deck, output_path, theme)


# ============================================================
# EXAMPLE USAGE
# ============================================================

if __name__ == "__main__":
    # Example deck
    example_deck = {
        "title": "Test Presentation",
        "theme_colors": {
            "primary_80": "#1B2A4A",
            "primary_60": "#3D5A80",
            "primary_40": "#6B8AB0",
            "primary_20": "#B0C4DE",
            "primary_10": "#DFE8F2",
            "primary_5": "#F0F4F8",
            "primary_90": "#122040",
            "primary_100": "#0D1525",
            "accent": "#2A9D8F",
            "background": "#FFFFFF",
            "surface_card": "#FFFFFF"
        },
        "slides": [
            {
                "id": "cover",
                "slide_type": "cover",
                "layout": "centered",
                "background": {"type": "dark", "color": "#0D1525"},
                "content": [
                    {"text": "Annual Report 2024", "style": {"font_size": 40, "font_weight": "bold", "color": "#FFFFFF", "text_align": "center"}},
                    {"text": "Business Performance Overview", "style": {"font_size": 18, "color": "rgba(255,255,255,0.7)", "text_align": "center"}}
                ]
            },
            {
                "id": "content_1",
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
                            {"title": "Market Expansion", "description": "Entered 5 new regional markets"}
                        ]
                    }
                ]
            }
        ]
    }
    
    converter = PPTXConverter()
    converter.convert_deck(example_deck)
    converter.save("/home/z/my-project/download/test_output.pptx")
    print("PPTX saved to /home/z/my-project/download/test_output.pptx")
