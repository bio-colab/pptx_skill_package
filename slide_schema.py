"""
============================================================
PPTX SLIDE SCHEMA - JSON Schema Definition for Slides
============================================================

This module defines the structured JSON schema for slide objects.
The LLM should output slides following this schema, which can then
be rendered to HTML and converted to PPTX.

Author: Custom PPTX Skill Package
Version: 1.0.0
"""

from dataclasses import dataclass, field
from typing import List, Optional, Dict, Any, Union
from enum import Enum
import json


# ============================================================
# ENUMS
# ============================================================

class SlideType(Enum):
    """Types of slides"""
    COVER = "cover"
    TOC = "toc"
    CONTENT = "content"
    DIVIDER = "divider"
    CLOSING = "closing"


class LayoutType(Enum):
    """Layout patterns"""
    CENTERED = "centered"
    SPLIT = "split"
    GRID = "grid"
    LIST = "list"
    FOCUS = "focus"
    FULL_BLEED = "full_bleed"
    TIMELINE = "timeline"


class BackgroundType(Enum):
    """Background treatments"""
    LIGHT = "light"
    DARK = "dark"
    IMAGE = "image"
    SURFACE = "surface"


class CardStyle(Enum):
    """Card visual styles"""
    SHADOW_FLOAT = "shadow_float"
    OUTLINE = "outline"
    SOLID_FILL = "solid_fill"
    LEFT_ACCENT = "left_accent"
    DARK_CARD = "dark_card"


# ============================================================
# DATA CLASSES
# ============================================================

@dataclass
class TextStyle:
    """Text styling configuration"""
    font_size: int = 15  # pt
    font_weight: str = "normal"  # normal, bold
    color: str = "#1B2A4A"  # hex color
    font_family: str = "Microsoft YaHei"
    line_height: float = 1.5
    text_align: str = "left"  # left, center, right


@dataclass
class TextBlock:
    """A block of text content"""
    text: str
    style: TextStyle = field(default_factory=TextStyle)
    
    def to_dict(self) -> dict:
        return {
            "text": self.text,
            "style": {
                "font_size": self.style.font_size,
                "font_weight": self.style.font_weight,
                "color": self.style.color,
                "font_family": self.style.font_family,
                "line_height": self.style.line_height,
                "text_align": self.style.text_align
            }
        }


@dataclass
class BulletItem:
    """A single bullet point"""
    title: str
    description: Optional[str] = None
    
    def to_dict(self) -> dict:
        result = {"title": self.title}
        if self.description:
            result["description"] = self.description
        return result


@dataclass
class BulletList:
    """List of bullet points"""
    items: List[BulletItem]
    style: str = "accent_bar"  # accent_bar, numbered, simple
    
    def to_dict(self) -> dict:
        return {
            "type": "bullet_list",
            "style": self.style,
            "items": [item.to_dict() for item in self.items]
        }


@dataclass
class KPICard:
    """A KPI/metric card"""
    value: str  # e.g., "86%", "$2.4M", "+32%"
    label: str
    trend: Optional[str] = None  # e.g., "↑ 12%"
    
    def to_dict(self) -> dict:
        result = {"value": self.value, "label": self.label}
        if self.trend:
            result["trend"] = self.trend
        return result


@dataclass
class KPIRow:
    """Row of KPI cards"""
    cards: List[KPICard]
    
    def to_dict(self) -> dict:
        return {
            "type": "kpi_row",
            "cards": [card.to_dict() for card in self.cards]
        }


@dataclass
class ImageAsset:
    """Image configuration"""
    src: str  # local path or URL
    width: Optional[int] = None  # pt
    height: Optional[int] = None  # pt
    object_fit: str = "cover"  # cover, contain
    border_radius: int = 0
    
    def to_dict(self) -> dict:
        return {
            "src": self.src,
            "width": self.width,
            "height": self.height,
            "object_fit": self.object_fit,
            "border_radius": self.border_radius
        }


@dataclass
class Card:
    """A content card"""
    title: Optional[str] = None
    content: Optional[Union[TextBlock, BulletList, KPIRow]] = None
    image: Optional[ImageAsset] = None
    style: CardStyle = CardStyle.SHADOW_FLOAT
    width: Optional[int] = None  # pt, None = auto
    
    def to_dict(self) -> dict:
        result = {"style": self.style.value}
        if self.title:
            result["title"] = self.title
        if self.content:
            result["content"] = self.content.to_dict() if hasattr(self.content, 'to_dict') else self.content
        if self.image:
            result["image"] = self.image.to_dict()
        if self.width:
            result["width"] = self.width
        return result


@dataclass
class Column:
    """A column in a layout"""
    width_percent: int  # percentage of slide width
    content: List[Union[TextBlock, BulletList, KPIRow, Card, ImageAsset]]
    background: Optional[str] = None  # hex color
    vertical_align: str = "center"  # top, center, bottom
    
    def to_dict(self) -> dict:
        return {
            "width_percent": self.width_percent,
            "content": [c.to_dict() if hasattr(c, 'to_dict') else c for c in self.content],
            "background": self.background,
            "vertical_align": self.vertical_align
        }


@dataclass
class TitleBar:
    """Page header/title bar"""
    title: str
    style: str = "dark"  # dark, accent, transparent, inline
    subtitle: Optional[str] = None
    
    def to_dict(self) -> dict:
        result = {"title": self.title, "style": self.style}
        if self.subtitle:
            result["subtitle"] = self.subtitle
        return result


@dataclass
class Background:
    """Slide background configuration"""
    type: BackgroundType
    color: Optional[str] = None  # hex color for solid
    image: Optional[ImageAsset] = None  # for image background
    mask_color: Optional[str] = None  # rgba for image mask
    mask_opacity: float = 0.75
    
    def to_dict(self) -> dict:
        result = {"type": self.type.value}
        if self.color:
            result["color"] = self.color
        if self.image:
            result["image"] = self.image.to_dict()
        if self.mask_color:
            result["mask_color"] = self.mask_color
            result["mask_opacity"] = self.mask_opacity
        return result


@dataclass
class Slide:
    """Complete slide definition"""
    id: str
    slide_type: SlideType
    layout: LayoutType
    background: Background
    title_bar: Optional[TitleBar] = None
    columns: List[Column] = field(default_factory=list)
    content: List[Union[TextBlock, BulletList, KPIRow, Card, ImageAsset]] = field(default_factory=list)
    metadata: Dict[str, Any] = field(default_factory=dict)
    
    def to_dict(self) -> dict:
        result = {
            "id": self.id,
            "slide_type": self.slide_type.value,
            "layout": self.layout.value,
            "background": self.background.to_dict(),
            "columns": [c.to_dict() for c in self.columns],
            "content": [c.to_dict() if hasattr(c, 'to_dict') else c for c in self.content]
        }
        if self.title_bar:
            result["title_bar"] = self.title_bar.to_dict()
        if self.metadata:
            result["metadata"] = self.metadata
        return result
    
    def to_json(self, indent: int = 2) -> str:
        return json.dumps(self.to_dict(), ensure_ascii=False, indent=indent)


# ============================================================
# SLIDE FACTORY - Helper functions for common slide types
# ============================================================

class SlideFactory:
    """Factory for creating common slide types"""
    
    @staticmethod
    def cover_slide(
        title: str,
        subtitle: str = "",
        presenter: str = "",
        date: str = "",
        theme_colors: dict = None,
        image_path: str = None
    ) -> Slide:
        """Create a cover slide"""
        colors = theme_colors or {}
        
        if image_path:
            background = Background(
                type=BackgroundType.IMAGE,
                image=ImageAsset(src=image_path),
                mask_color=colors.get("primary_90", "#122040"),
                mask_opacity=0.75
            )
        else:
            background = Background(
                type=BackgroundType.DARK,
                color=colors.get("primary_100", "#0D1525")
            )
        
        content = [
            TextBlock(
                text=title,
                style=TextStyle(
                    font_size=40,
                    font_weight="bold",
                    color="#FFFFFF",
                    text_align="center"
                )
            ),
            TextBlock(
                text=subtitle,
                style=TextStyle(
                    font_size=18,
                    color="rgba(255,255,255,0.7)",
                    text_align="center"
                )
            ),
            TextBlock(
                text=f"{presenter} · {date}",
                style=TextStyle(
                    font_size=13,
                    color="rgba(255,255,255,0.5)",
                    text_align="center"
                )
            )
        ]
        
        return Slide(
            id="cover",
            slide_type=SlideType.COVER,
            layout=LayoutType.CENTERED,
            background=background,
            content=content
        )
    
    @staticmethod
    def content_bullets_slide(
        title: str,
        bullets: List[Dict[str, str]],
        theme_colors: dict = None
    ) -> Slide:
        """Create a content slide with bullet points"""
        colors = theme_colors or {}
        
        bullet_items = [
            BulletItem(
                title=b.get("title", ""),
                description=b.get("description")
            )
            for b in bullets
        ]
        
        return Slide(
            id=f"content_{title[:20]}",
            slide_type=SlideType.CONTENT,
            layout=LayoutType.LIST,
            background=Background(type=BackgroundType.LIGHT),
            title_bar=TitleBar(title=title, style="dark"),
            content=[BulletList(items=bullet_items, style="accent_bar")]
        )
    
    @staticmethod
    def kpi_slide(
        title: str,
        metrics: List[Dict[str, str]],
        theme_colors: dict = None
    ) -> Slide:
        """Create a KPI dashboard slide"""
        colors = theme_colors or {}
        
        kpi_cards = [
            KPICard(
                value=m.get("value", ""),
                label=m.get("label", ""),
                trend=m.get("trend")
            )
            for m in metrics
        ]
        
        return Slide(
            id=f"kpi_{title[:20]}",
            slide_type=SlideType.CONTENT,
            layout=LayoutType.GRID,
            background=Background(type=BackgroundType.SURFACE),
            title_bar=TitleBar(title=title, style="dark"),
            content=[KPIRow(cards=kpi_cards)]
        )
    
    @staticmethod
    def split_slide(
        title: str,
        left_content: List[dict],
        right_content: List[dict],
        theme_colors: dict = None
    ) -> Slide:
        """Create a two-column split slide"""
        colors = theme_colors or {}
        
        left_column = Column(
            width_percent=50,
            content=left_content,
            vertical_align="center"
        )
        
        right_column = Column(
            width_percent=50,
            content=right_content,
            vertical_align="center"
        )
        
        return Slide(
            id=f"split_{title[:20]}",
            slide_type=SlideType.CONTENT,
            layout=LayoutType.SPLIT,
            background=Background(type=BackgroundType.LIGHT),
            title_bar=TitleBar(title=title, style="dark"),
            columns=[left_column, right_column]
        )
    
    @staticmethod
    def closing_slide(
        thank_you_text: str = "Thank You",
        contact_info: str = "",
        theme_colors: dict = None
    ) -> Slide:
        """Create a closing slide"""
        colors = theme_colors or {}
        
        content = [
            TextBlock(
                text=thank_you_text,
                style=TextStyle(
                    font_size=48,
                    font_weight="bold",
                    color="#FFFFFF",
                    text_align="center"
                )
            )
        ]
        
        if contact_info:
            content.append(
                TextBlock(
                    text=contact_info,
                    style=TextStyle(
                        font_size=14,
                        color="rgba(255,255,255,0.6)",
                        text_align="center"
                    )
                )
            )
        
        return Slide(
            id="closing",
            slide_type=SlideType.CLOSING,
            layout=LayoutType.CENTERED,
            background=Background(
                type=BackgroundType.DARK,
                color=colors.get("primary_100", "#0D1525")
            ),
            content=content
        )


# ============================================================
# DECK - Collection of slides
# ============================================================

@dataclass
class Deck:
    """A complete presentation deck"""
    title: str
    theme: str  # theme name
    slides: List[Slide]
    theme_colors: Dict[str, str] = field(default_factory=dict)
    
    def to_dict(self) -> dict:
        return {
            "title": self.title,
            "theme": self.theme,
            "theme_colors": self.theme_colors,
            "slides": [s.to_dict() for s in self.slides]
        }
    
    def to_json(self, indent: int = 2) -> str:
        return json.dumps(self.to_dict(), ensure_ascii=False, indent=indent)
    
    def add_slide(self, slide: Slide) -> None:
        self.slides.append(slide)


# ============================================================
# EXAMPLE OUTPUT JSON SCHEMA
# ============================================================

SLIDE_JSON_SCHEMA = """
{
  "title": "Annual Report 2024",
  "theme": "ocean",
  "theme_colors": {
    "primary_100": "#0D1525",
    "primary_90": "#122040",
    "primary_80": "#1B2A4A",
    "primary_60": "#3D5A80",
    "primary_40": "#6B8AB0",
    "primary_20": "#B0C4DE",
    "primary_10": "#DFE8F2",
    "primary_5": "#F0F4F8",
    "accent": "#2A9D8F",
    "background": "#FFFFFF",
    "surface": "#F0F4F8",
    "on_dark": "#FFFFFF"
  },
  "slides": [
    {
      "id": "cover",
      "slide_type": "cover",
      "layout": "centered",
      "background": {
        "type": "dark",
        "color": "#0D1525"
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
        }
      ]
    },
    {
      "id": "content_key_achievements",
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
  ]
}
"""
