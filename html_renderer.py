"""
============================================================
HTML RENDERER - Slide to HTML Conversion Engine
============================================================

This module converts slide objects to HTML for rendering
and preview before PPTX conversion.

SLIDE CANVAS: 720pt × 405pt (16:9 aspect ratio)

Author: Custom PPTX Skill Package
Version: 1.0.0
"""

from typing import Dict, List, Optional, Any
import json
import os


# ============================================================
# CONSTANTS
# ============================================================

SLIDE_WIDTH = 720  # pt
SLIDE_HEIGHT = 405  # pt
PAGE_MARGIN_LEFT = 48  # pt
PAGE_MARGIN_RIGHT = 48  # pt
PAGE_MARGIN_TOP = 40  # pt
PAGE_MARGIN_BOTTOM = 36  # pt
CONTENT_WIDTH = SLIDE_WIDTH - PAGE_MARGIN_LEFT - PAGE_MARGIN_RIGHT  # 624pt


# ============================================================
# CARD STYLE TEMPLATES
# ============================================================

CARD_STYLES = {
    "shadow_float": (
        "background:{bg_color}; border-radius:10pt; "
        "box-shadow:0 2pt 8pt rgba(0,0,0,0.08); padding:20pt;"
    ),
    "outline": (
        "background:transparent; border:1.5pt solid {border_color}; "
        "border-radius:10pt; padding:20pt; box-shadow:none;"
    ),
    "solid_fill": (
        "background:{bg_color}; border-radius:10pt; padding:20pt; "
        "border:none; box-shadow:none;"
    ),
    "left_accent": (
        "background:{bg_color}; border-left:4pt solid {accent}; "
        "border-radius:0 10pt 10pt 0; padding:16pt 20pt; box-shadow:none;"
    ),
    "dark_card": (
        "background:{dark_bg}; border-radius:10pt; padding:20pt; "
        "color:{text_color}; box-shadow:none;"
    )
}


# ============================================================
# HTML RENDERER CLASS
# ============================================================

class HTMLRenderer:
    """Converts slide objects to HTML"""
    
    def __init__(self, theme: Dict):
        """
        Initialize with theme configuration.
        
        Args:
            theme: Theme dict from ThemeManager.get_theme()
        """
        self.theme = theme
        self.colors = theme.get("colors", {})
        self.fonts = theme.get("fonts", {})
    
    def get_color(self, key: str, default: str = "#000000") -> str:
        """Get color from theme palette"""
        return self.colors.get(key, default)
    
    def get_font(self, key: str) -> str:
        """Get font family from theme"""
        return self.fonts.get(key, "Microsoft YaHei")
    
    # --------------------------------------------------------
    # MAIN RENDER METHODS
    # --------------------------------------------------------
    
    def render_slide(self, slide: Dict) -> str:
        """
        Render a complete slide to HTML.
        
        Args:
            slide: Slide dict from slide_schema.Slide.to_dict()
        
        Returns:
            HTML string
        """
        slide_type = slide.get("slide_type", "content")
        
        # Route to specific renderer based on type
        if slide_type == "cover":
            return self._render_cover_slide(slide)
        elif slide_type == "toc":
            return self._render_toc_slide(slide)
        elif slide_type == "divider":
            return self._render_divider_slide(slide)
        elif slide_type == "closing":
            return self._render_closing_slide(slide)
        else:
            return self._render_content_slide(slide)
    
    def render_deck(self, deck: Dict) -> List[str]:
        """
        Render all slides in a deck.
        
        Args:
            deck: Deck dict from slide_schema.Deck.to_dict()
        
        Returns:
            List of HTML strings, one per slide
        """
        return [self.render_slide(slide) for slide in deck.get("slides", [])]
    
    # --------------------------------------------------------
    # SLIDE TYPE RENDERERS
    # --------------------------------------------------------
    
    def _render_cover_slide(self, slide: Dict) -> str:
        """Render cover/title slide"""
        bg = slide.get("background", {})
        content = slide.get("content", [])
        
        # Background style
        body_style = self._get_body_style(bg)
        
        # Build content
        content_html = self._build_cover_content(content)
        
        return f"""<!DOCTYPE html>
<html>
<head>
<meta charset="UTF-8">
<style>
* {{ margin: 0; padding: 0; box-sizing: border-box; }}
</style>
</head>
<body style="{body_style}">
{content_html}
</body>
</html>"""
    
    def _render_content_slide(self, slide: Dict) -> str:
        """Render standard content slide"""
        bg = slide.get("background", {})
        title_bar = slide.get("title_bar")
        content = slide.get("content", [])
        columns = slide.get("columns", [])
        
        # Background style
        body_style = self._get_body_style(bg)
        
        # Title bar HTML
        title_bar_html = ""
        if title_bar:
            title_bar_html = self._build_title_bar(title_bar)
        
        # Content area HTML
        if columns:
            content_html = self._build_columns(columns)
        else:
            content_html = self._build_content_area(content)
        
        return f"""<!DOCTYPE html>
<html>
<head>
<meta charset="UTF-8">
<style>
* {{ margin: 0; padding: 0; box-sizing: border-box; }}
</style>
</head>
<body style="{body_style}">
{title_bar_html}
{content_html}
</body>
</html>"""
    
    def _render_toc_slide(self, slide: Dict) -> str:
        """Render table of contents slide"""
        return self._render_content_slide(slide)
    
    def _render_divider_slide(self, slide: Dict) -> str:
        """Render section divider slide"""
        bg = slide.get("background", {})
        content = slide.get("content", [])
        
        body_style = self._get_body_style(bg)
        content_html = self._build_cover_content(content)
        
        return f"""<!DOCTYPE html>
<html>
<head>
<meta charset="UTF-8">
<style>
* {{ margin: 0; padding: 0; box-sizing: border-box; }}
</style>
</head>
<body style="{body_style}">
{content_html}
</body>
</html>"""
    
    def _render_closing_slide(self, slide: Dict) -> str:
        """Render closing/thank you slide"""
        return self._render_cover_slide(slide)
    
    # --------------------------------------------------------
    # COMPONENT BUILDERS
    # --------------------------------------------------------
    
    def _get_body_style(self, bg: Dict) -> str:
        """Generate body style from background config"""
        bg_type = bg.get("type", "light")
        
        base_style = (
            f"width:{SLIDE_WIDTH}pt; height:{SLIDE_HEIGHT}pt; "
            f"margin:0; padding:0; overflow:hidden; "
            f"font-family:'{self.get_font('cjk_body')}',sans-serif; "
            f"display:flex; flex-direction:column;"
        )
        
        if bg_type == "dark":
            color = bg.get("color", self.get_color("primary_100", "#0D1525"))
            return f"{base_style} background-color:{color};"
        
        elif bg_type == "image":
            img = bg.get("image", {})
            src = img.get("src", "")
            mask_color = bg.get("mask_color", self.get_color("primary_90", "#122040"))
            mask_opacity = bg.get("mask_opacity", 0.75)
            
            # Parse mask color for rgba
            r, g, b = self._hex_to_rgb(mask_color)
            
            return (
                f"{base_style} "
                f"background-image:url('{src}'); background-size:cover; "
                f"background-position:center;"
            )
        
        elif bg_type == "surface":
            return f"{base_style} background-color:{self.get_color('surface', '#F0F4F8')};"
        
        else:  # light
            return f"{base_style} background-color:{self.get_color('background', '#FFFFFF')};"
    
    def _build_title_bar(self, title_bar: Dict) -> str:
        """Build title bar HTML"""
        title = title_bar.get("title", "")
        style = title_bar.get("style", "dark")
        
        if style == "accent":
            bg_color = self.get_color("accent", "#2A9D8F")
            text_color = "#FFFFFF"
        elif style == "transparent":
            return f"""<div style="padding:{PAGE_MARGIN_TOP}pt {PAGE_MARGIN_RIGHT}pt 12pt {PAGE_MARGIN_LEFT}pt; border-bottom:2pt solid {self.get_color('primary_20', '#B0C4DE')};">
    <h2 style="font-size:28pt; font-weight:bold; color:{self.get_color('primary_80', '#1B2A4A')}; margin:0;">{title}</h2>
</div>"""
        elif style == "inline":
            return ""
        else:  # dark
            bg_color = self.get_color("primary_90", "#122040")
            text_color = "#FFFFFF"
        
        return f"""<div style="width:{SLIDE_WIDTH}pt; height:56pt; background:{bg_color}; display:flex; align-items:center; padding:0 {PAGE_MARGIN_RIGHT}pt 0 {PAGE_MARGIN_LEFT}pt;">
    <h2 style="font-size:22pt; font-weight:bold; color:{text_color}; margin:0;">{title}</h2>
</div>"""
    
    def _build_cover_content(self, content: List) -> str:
        """Build cover/divider content (centered)"""
        elements = []
        
        for item in content:
            text = item.get("text", "")
            style = item.get("style", {})
            elements.append(self._build_text_block(text, style, centered=True))
        
        inner_content = "\n".join(elements)
        
        return f"""<div style="flex:1; display:flex; flex-direction:column; justify-content:center; align-items:center; padding:0 80pt;">
{inner_content}
</div>"""
    
    def _build_content_area(self, content: List) -> str:
        """Build main content area"""
        if not content:
            return f'<div style="flex:1; padding:{PAGE_MARGIN_TOP}pt {PAGE_MARGIN_RIGHT}pt {PAGE_MARGIN_BOTTOM}pt {PAGE_MARGIN_LEFT}pt;"></div>'
        
        elements = []
        
        for item in content:
            item_type = item.get("type", "text_block")
            
            if item_type == "bullet_list":
                elements.append(self._build_bullet_list(item))
            elif item_type == "kpi_row":
                elements.append(self._build_kpi_row(item))
            else:
                text = item.get("text", "")
                style = item.get("style", {})
                elements.append(self._build_text_block(text, style))
        
        inner_content = "\n".join(elements)
        
        return f"""<div style="flex:1; display:flex; flex-direction:column; justify-content:center; padding:{PAGE_MARGIN_TOP}pt {PAGE_MARGIN_RIGHT}pt {PAGE_MARGIN_BOTTOM}pt {PAGE_MARGIN_LEFT}pt; gap:12pt;">
{inner_content}
</div>"""
    
    def _build_columns(self, columns: List) -> str:
        """Build multi-column layout"""
        column_htmls = []
        
        for col in columns:
            width_pct = col.get("width_percent", 50)
            width_pt = int(SLIDE_WIDTH * width_pct / 100)
            bg = col.get("background")
            valign = col.get("vertical_align", "center")
            
            content_items = col.get("content", [])
            content_html = self._build_column_content(content_items)
            
            style = f"width:{width_pt}pt; display:flex; flex-direction:column; justify-content:{valign};"
            if bg:
                style += f" background:{bg};"
            
            column_htmls.append(f"""<div style="{style}">
{content_html}
</div>""")
        
        columns_str = "\n".join(column_htmls)
        
        return f"""<div style="flex:1; display:flex; flex-direction:row;">
{columns_str}
</div>"""
    
    def _build_column_content(self, content: List) -> str:
        """Build content for a column"""
        elements = []
        
        for item in content:
            if isinstance(item, str):
                elements.append(f"<p>{item}</p>")
            elif isinstance(item, dict):
                item_type = item.get("type", "text_block")
                
                if item_type == "bullet_list":
                    elements.append(self._build_bullet_list(item))
                elif item_type == "kpi_row":
                    elements.append(self._build_kpi_row(item))
                else:
                    text = item.get("text", "")
                    style = item.get("style", {})
                    elements.append(self._build_text_block(text, style))
        
        return "\n".join(elements)
    
    def _build_text_block(self, text: str, style: Dict, centered: bool = False) -> str:
        """Build text block HTML"""
        font_size = style.get("font_size", 15)
        font_weight = style.get("font_weight", "normal")
        color = style.get("color", self.get_color("primary_80", "#1B2A4A"))
        font_family = style.get("font_family", self.get_font("cjk_body"))
        line_height = style.get("line_height", 1.5)
        text_align = style.get("text_align", "center" if centered else "left")
        
        return f'<p style="font-size:{font_size}pt; font-weight:{font_weight}; color:{color}; font-family:\'{font_family}\',sans-serif; line-height:{line_height}; text-align:{text_align}; margin:0;">{text}</p>'
    
    def _build_bullet_list(self, bullet_list: Dict) -> str:
        """Build bullet list HTML"""
        items = bullet_list.get("items", [])
        style = bullet_list.get("style", "accent_bar")
        
        item_htmls = []
        
        for item in items:
            title = item.get("title", "")
            desc = item.get("description")
            
            if style == "accent_bar":
                accent = self.get_color("accent", "#2A9D8F")
                
                if desc:
                    item_html = f"""<div style="display:flex; align-items:flex-start; gap:12pt;">
    <div style="width:3pt; min-height:36pt; background:{accent}; border-radius:2pt; margin-top:2pt;"></div>
    <div style="flex:1; min-width:0;">
        <p style="font-size:15pt; font-weight:bold; color:{self.get_color('primary_80')}; margin:0 0 4pt 0; line-height:1.5;">{title}</p>
        <p style="font-size:15pt; color:{self.get_color('primary_60')}; margin:0; line-height:1.5;">{desc}</p>
    </div>
</div>"""
                else:
                    item_html = f"""<div style="display:flex; align-items:center; gap:12pt;">
    <div style="width:3pt; height:20pt; background:{accent}; border-radius:2pt;"></div>
    <p style="font-size:15pt; color:{self.get_color('primary_80')}; margin:0; line-height:1.5;">{title}</p>
</div>"""
                
                item_htmls.append(item_html)
            
            elif style == "numbered":
                # Simple numbered list
                pass
            
            else:  # simple
                if desc:
                    item_htmls.append(f"<p style='font-size:15pt; margin:0 0 8pt 0;'><b>{title}</b> — {desc}</p>")
                else:
                    item_htmls.append(f"<p style='font-size:15pt; margin:0 0 8pt 0;'>• {title}</p>")
        
        items_str = "\n".join(item_htmls)
        
        return f"""<div style="display:flex; flex-direction:column; gap:12pt;">
{items_str}
</div>"""
    
    def _build_kpi_row(self, kpi_row: Dict) -> str:
        """Build KPI row HTML"""
        cards = kpi_row.get("cards", [])
        
        if not cards:
            return ""
        
        # Calculate card width based on number of cards
        num_cards = len(cards)
        gap = 16
        total_gap = gap * (num_cards - 1)
        available_width = CONTENT_WIDTH - total_gap
        card_width = available_width // num_cards
        
        card_htmls = []
        
        for card in cards:
            value = card.get("value", "")
            label = card.get("label", "")
            trend = card.get("trend")
            
            accent = self.get_color("accent", "#2A9D8F")
            
            card_html = f"""<div style="width:{card_width}pt; flex-shrink:0; background:{self.get_color('surface_card', '#FFFFFF')}; border-radius:10pt; padding:24pt 16pt; text-align:center; box-shadow:0 3pt 10pt rgba(0,0,0,0.08);">
    <p style="font-size:40pt; font-weight:bold; color:{accent}; margin:0 0 8pt 0; line-height:1; white-space:nowrap;">{value}</p>
    <p style="font-size:13pt; color:{self.get_color('primary_40')}; margin:0; line-height:1.4;">{label}</p>
</div>"""
            card_htmls.append(card_html)
        
        cards_str = "\n".join(card_htmls)
        
        return f"""<div style="display:flex; gap:{gap}pt;">
{cards_str}
</div>"""
    
    # --------------------------------------------------------
    # UTILITY METHODS
    # --------------------------------------------------------
    
    def _hex_to_rgb(self, hex_color: str) -> tuple:
        """Convert hex color to RGB tuple"""
        hex_color = hex_color.lstrip('#')
        return tuple(int(hex_color[i:i+2], 16) for i in (0, 2, 4))
    
    def _apply_card_style(self, style_name: str, **kwargs) -> str:
        """Apply a card style template"""
        template = CARD_STYLES.get(style_name, CARD_STYLES["shadow_float"])
        
        # Default values
        defaults = {
            "bg_color": self.get_color("surface_card", "#FFFFFF"),
            "border_color": self.get_color("primary_20", "#B0C4DE"),
            "accent": self.get_color("accent", "#2A9D8F"),
            "dark_bg": self.get_color("primary_90", "#122040"),
            "text_color": self.get_color("on_dark", "#FFFFFF")
        }
        defaults.update(kwargs)
        
        return template.format(**defaults)


# ============================================================
# CONVENIENCE FUNCTIONS
# --------------------------------------------------------

def render_slide_to_html(slide: Dict, theme: Dict) -> str:
    """Convenience function to render a single slide"""
    renderer = HTMLRenderer(theme)
    return renderer.render_slide(slide)


def render_deck_to_html_files(deck: Dict, output_dir: str) -> List[str]:
    """
    Render all slides to HTML files.
    
    Args:
        deck: Deck dict from slide_schema.Deck.to_dict()
        output_dir: Directory to save HTML files
    
    Returns:
        List of file paths
    """
    os.makedirs(output_dir, exist_ok=True)
    
    renderer = HTMLRenderer(deck)
    file_paths = []
    
    for i, slide in enumerate(deck.get("slides", [])):
        html = renderer.render_slide(slide)
        file_path = os.path.join(output_dir, f"slide_{i:02d}.html")
        
        with open(file_path, 'w', encoding='utf-8') as f:
            f.write(html)
        
        file_paths.append(file_path)
    
    return file_paths


# ============================================================
# EXAMPLE USAGE
# ============================================================

if __name__ == "__main__":
    # Example slide
    example_slide = {
        "id": "content_1",
        "slide_type": "content",
        "layout": "list",
        "background": {"type": "light"},
        "title_bar": {
            "title": "Key Achievements",
            "style": "dark"
        },
        "content": [
            {
                "type": "bullet_list",
                "style": "accent_bar",
                "items": [
                    {"title": "Revenue Growth", "description": "Increased by 32% year-over-year"},
                    {"title": "Market Expansion", "description": "Entered 5 new regional markets"},
                    {"title": "Team Growth", "description": "Hired 150+ new employees"}
                ]
            }
        ]
    }
    
    example_theme = {
        "colors": {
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
        "fonts": {
            "cjk_body": "Microsoft YaHei"
        }
    }
    
    renderer = HTMLRenderer(example_theme)
    html = renderer.render_slide(example_slide)
    print(html)
