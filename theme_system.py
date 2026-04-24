"""
============================================================
THEME SYSTEM - Color Scales and Design Tokens
============================================================

This module provides a comprehensive theming system with:
- 15 preset themes with complete color scales
- HSL-based color derivation algorithm
- Font pairing configurations
- Theme selection logic

Author: Custom PPTX Skill Package
Version: 1.0.0
"""

from typing import Dict, Tuple, Optional
import colorsys
import re


# ============================================================
# COLOR UTILITIES
# ============================================================

def hex_to_hsl(hex_color: str) -> Tuple[float, float, float]:
    """Convert hex color to HSL (0-360, 0-100, 0-100)"""
    hex_color = hex_color.lstrip('#')
    r, g, b = [int(hex_color[i:i+2], 16) / 255.0 for i in (0, 2, 4)]
    h, l, s = colorsys.rgb_to_hls(r, g, b)
    return h * 360, s * 100, l * 100


def hsl_to_hex(h: float, s: float, l: float) -> str:
    """Convert HSL to hex color"""
    h, s, l = h / 360, s / 100, l / 100
    r, g, b = colorsys.hls_to_rgb(h, l, s)
    return f"#{int(r*255):02x}{int(g*255):02x}{int(b*255):02x}".upper()


def generate_color_scale(primary_hex: str) -> Dict[str, str]:
    """
    Generate 8-level color scale from a primary color.
    
    Algorithm:
    - Keep Hue constant
    - Dark levels (100, 90, 80): Increase saturation by 10%
    - Light levels (60, 40, 20, 10, 5): Reduce saturation progressively
    - Assign lightness per predefined levels
    
    Returns dict with keys: primary_100, primary_90, primary_80, 
    primary_60, primary_40, primary_20, primary_10, primary_5
    """
    h, s, l = hex_to_hsl(primary_hex)
    
    # Lightness levels for each scale
    lightness_levels = {
        'primary_100': 8,   # Darkest
        'primary_90': 15,
        'primary_80': 25,   # Main color reference (should match input)
        'primary_60': 45,
        'primary_40': 60,
        'primary_20': 80,
        'primary_10': 90,
        'primary_5': 96     # Near white
    }
    
    # Saturation multipliers
    sat_multipliers = {
        'primary_100': 1.1,
        'primary_90': 1.1,
        'primary_80': 1.0,
        'primary_60': 0.9,
        'primary_40': 0.6,
        'primary_20': 0.4,
        'primary_10': 0.3,
        'primary_5': 0.2
    }
    
    scale = {}
    for level, target_l in lightness_levels.items():
        # Calculate saturation for this level
        new_s = min(s * sat_multipliers[level], 100)
        scale[level] = hsl_to_hex(h, new_s, target_l)
    
    return scale


# ============================================================
# PRESET THEMES
# ============================================================

THEMES = {
    "ocean": {
        "name": "Ocean",
        "description": "Deep Sea Blue - Professional, trustworthy",
        "suitable_for": ["work_reports", "business_proposals", "company_introductions"],
        "primary": "#1B2A4A",
        "accent_a": "#2A9D8F",  # Teal (default)
        "accent_b": "#D7A460",  # Warm gold
        "accent_c": "#6C92E0",  # Bright blue
        "fonts": {
            "cjk_title": "Microsoft YaHei",
            "cjk_body": "Microsoft YaHei",
            "latin_title": "Gill Sans MT",
            "latin_body": "Gill Sans MT"
        },
        "image_keywords": ["ocean", "deep blue", "corporate", "skyline", "technology"],
        "mask_color": "rgba(18,32,64,0.75)"
    },
    
    "graphite": {
        "name": "Graphite",
        "description": "Graphite Gray - Modern, restrained, clean",
        "suitable_for": ["tech_products", "reports", "technical_sharing"],
        "primary": "#2D3436",
        "accent_a": "#D77860",  # Coral red
        "accent_b": "#6BCB77",  # Emerald green
        "accent_c": "#9B8EC4",  # Light purple
        "fonts": {
            "cjk_title": "SimHei",
            "cjk_body": "Microsoft YaHei",
            "latin_title": "Century Gothic",
            "latin_body": "Corbel"
        },
        "image_keywords": ["architecture", "minimal", "technology", "monochrome"],
        "mask_color": "rgba(34,40,41,0.75)"
    },
    
    "forest": {
        "name": "Forest",
        "description": "Forest Green - Natural, serene, organic",
        "suitable_for": ["education", "humanities", "esg", "sustainability"],
        "primary": "#1B4332",
        "accent_a": "#DCBD74",  # Golden
        "accent_b": "#E18C70",  # Coral
        "accent_c": "#7EC8B0",  # Mint
        "fonts": {
            "cjk_title": "SimSun",
            "cjk_body": "Microsoft YaHei",
            "latin_title": "Palatino Linotype",
            "latin_body": "Corbel"
        },
        "image_keywords": ["forest", "nature", "leaves", "sustainability"],
        "mask_color": "rgba(18,45,31,0.75)"
    },
    
    "twilight": {
        "name": "Twilight",
        "description": "Dark Night Purple - Creative, unique",
        "suitable_for": ["creative_proposals", "brand_planning", "design"],
        "primary": "#2D2B55",
        "accent_a": "#9B50F5",  # Electric purple
        "accent_b": "#E3B27D",  # Warm orange
        "accent_c": "#5EC4D4",  # Sky blue
        "fonts": {
            "cjk_title": "Microsoft YaHei",
            "cjk_body": "Microsoft YaHei",
            "latin_title": "Candara",
            "latin_body": "Candara"
        },
        "image_keywords": ["galaxy", "night sky", "aurora", "creative", "neon"],
        "mask_color": "rgba(33,31,64,0.75)"
    },
    
    "sandstone": {
        "name": "Sandstone",
        "description": "Warm Sand - Premium, warm, grand",
        "suitable_for": ["investment", "real_estate", "luxury", "finance"],
        "primary": "#3C2415",
        "accent_a": "#C09E30",  # Gold
        "accent_b": "#D4766A",  # Ochre red
        "accent_c": "#8BB174",  # Olive
        "fonts": {
            "cjk_title": "SimSun",
            "cjk_body": "Microsoft YaHei",
            "latin_title": "Palatino Linotype",
            "latin_body": "Corbel"
        },
        "image_keywords": ["luxury", "gold", "marble", "elegant"],
        "mask_color": "rgba(45,27,16,0.75)"
    },
    
    "mono": {
        "name": "Mono",
        "description": "Minimalist Black - Sharp, visual impact",
        "suitable_for": ["product_launches", "minimalist", "photography"],
        "primary": "#1A1A1A",
        "accent_a": "#E6754C",  # Burnt orange
        "accent_b": "#4ECDC4",  # Cyan
        "accent_c": "#C44569",  # Rose
        "fonts": {
            "cjk_title": "Microsoft YaHei",
            "cjk_body": "Microsoft YaHei",
            "latin_title": "Arial",
            "latin_body": "Arial"
        },
        "image_keywords": ["minimal", "black white", "contrast", "product"],
        "mask_color": "rgba(20,20,20,0.75)"
    },
    
    "deep_mineral": {
        "name": "Deep Mineral",
        "description": "Dark Night Blue - High-end, immersive",
        "suitable_for": ["tech_launches", "keynotes", "data_dashboards"],
        "primary": "#FFFFFF",  # Inverted - text is light
        "background_override": "#162235",  # Dark background
        "accent_a": "#44D1E4",  # Electric cyan
        "accent_b": "#EDCD82",  # Warm yellow
        "accent_c": "#E65174",  # Rose
        "fonts": {
            "cjk_title": "Microsoft YaHei",
            "cjk_body": "Microsoft YaHei",
            "latin_title": "Trebuchet MS",
            "latin_body": "Corbel"
        },
        "is_dark_theme": True,
        "image_keywords": ["dark blue", "night city", "data visualization"],
        "mask_color": "rgba(16,26,40,0.70)"
    },
    
    "warm_retro": {
        "name": "Warm Retro",
        "description": "Vintage Warmth - Cultured, warm",
        "suitable_for": ["cultural_events", "humanities", "food", "lifestyle"],
        "primary": "#2A4A3A",
        "background_override": "#F4F1E9",  # Warm off-white
        "accent_a": "#C89F62",  # Antique gold
        "accent_b": "#C06C58",  # Copper red
        "accent_c": "#7BA68C",  # Moss green
        "fonts": {
            "cjk_title": "SimSun",
            "cjk_body": "Microsoft YaHei",
            "latin_title": "Palatino Linotype",
            "latin_body": "Garamond"
        },
        "image_keywords": ["vintage", "warm light", "craft", "coffee"],
        "mask_color": "rgba(30,40,34,0.75)"
    },
    
    "coral": {
        "name": "Coral",
        "description": "Coral Pink - Warm, vibrant, youthful",
        "suitable_for": ["brand_marketing", "consumer_products", "lifestyle"],
        "primary": "#8B3A4A",
        "accent_a": "#E2A574",  # Warm peach
        "accent_b": "#DC755B",  # Burnt sienna
        "accent_c": "#6BC5B8",  # Mint contrast
        "fonts": {
            "cjk_title": "Microsoft YaHei",
            "cjk_body": "Microsoft YaHei",
            "latin_title": "Candara",
            "latin_body": "Corbel"
        },
        "image_keywords": ["pink", "flowers", "beauty", "lifestyle"],
        "mask_color": "rgba(100,42,54,0.75)"
    },
    
    "mint": {
        "name": "Mint",
        "description": "Mint Green - Fresh, clean, health-oriented",
        "suitable_for": ["healthcare", "wellness", "eco_friendly", "food"],
        "primary": "#1A6B5A",
        "accent_a": "#E3987D",  # Warm coral
        "accent_b": "#DEC363",  # Golden yellow
        "accent_c": "#8574E2",  # Medium slate blue
        "fonts": {
            "cjk_title": "Microsoft YaHei",
            "cjk_body": "Microsoft YaHei",
            "latin_title": "Gill Sans MT",
            "latin_body": "Corbel"
        },
        "image_keywords": ["mint", "fresh", "health", "botanical"],
        "mask_color": "rgba(18,78,64,0.75)"
    },
    
    "azure": {
        "name": "Azure",
        "description": "Sky Blue - Open, lightweight, approachable",
        "suitable_for": ["saas", "ai_tech", "onboarding", "training"],
        "primary": "#1E5F8C",
        "accent_a": "#FF6B2B",  # Electric orange
        "accent_b": "#DD5F5F",  # Red
        "accent_c": "#9270E1",  # Violet
        "fonts": {
            "cjk_title": "Microsoft YaHei",
            "cjk_body": "Microsoft YaHei",
            "latin_title": "Trebuchet MS",
            "latin_body": "Corbel"
        },
        "image_keywords": ["sky", "cloud", "technology", "software"],
        "mask_color": "rgba(20,68,104,0.75)"
    },
    
    "ember": {
        "name": "Ember",
        "description": "Amber Red - Bold, energetic, high-impact",
        "suitable_for": ["annual_events", "product_launches", "sales_campaigns"],
        "primary": "#8B2500",
        "accent_a": "#F04828",  # Fire orange
        "accent_b": "#2EC4B6",  # Teal contrast
        "accent_c": "#EC7979",  # Coral red
        "fonts": {
            "cjk_title": "SimHei",
            "cjk_body": "Microsoft YaHei",
            "latin_title": "Arial",
            "latin_body": "Corbel"
        },
        "image_keywords": ["fire", "red", "energy", "celebration"],
        "mask_color": "rgba(100,26,0,0.75)"
    },
    
    "volt": {
        "name": "Volt",
        "description": "Electric / Startup Dark - Aggressive, high-energy",
        "suitable_for": ["ai_tech", "startup_pitches", "digital_innovation"],
        "primary": "#FFFFFF",
        "background_override": "#080B14",
        "accent_a": "#00F5A0",  # Electric mint-green
        "accent_b": "#FF5E3A",  # Electric orange
        "accent_c": "#A855F7",  # Electric purple
        "fonts": {
            "cjk_title": "Microsoft YaHei",
            "cjk_body": "Microsoft YaHei",
            "latin_title": "Trebuchet MS",
            "latin_body": "Corbel"
        },
        "is_dark_theme": True,
        "image_keywords": ["neon", "futuristic", "startup", "code"],
        "mask_color": "rgba(5,7,16,0.70)"
    },
    
    "vermillion": {
        "name": "Vermillion",
        "description": "Chinese Red - Ceremonial, festive",
        "suitable_for": ["chinese_culture", "spring_festival", "traditions"],
        "primary": "#8B1A1A",
        "background_override": "#FDF8F2",  # Warm rice-paper white
        "accent_a": "#D4AF37",  # Chinese gold
        "accent_b": "#C4762A",  # Copper bronze
        "accent_c": "#2D6B8A",  # Cool blue contrast
        "fonts": {
            "cjk_title": "SimSun",
            "cjk_body": "Microsoft YaHei",
            "latin_title": "Palatino Linotype",
            "latin_body": "Corbel"
        },
        "image_keywords": ["red lantern", "chinese architecture", "festival"],
        "mask_color": "rgba(107,20,20,0.75)"
    },
    
    "deep_forest": {
        "name": "Deep Forest",
        "description": "Dark Green - Calm, nature-tech fusion",
        "suitable_for": ["esg_reports", "sustainability", "ecology"],
        "primary": "#FFFFFF",
        "background_override": "#193328",
        "accent_a": "#D7D968",  # Electric lime
        "accent_b": "#E18C70",  # Coral orange
        "accent_c": "#85C5E0",  # Sky blue
        "fonts": {
            "cjk_title": "Microsoft YaHei",
            "cjk_body": "Microsoft YaHei",
            "latin_title": "Gill Sans MT",
            "latin_body": "Corbel"
        },
        "is_dark_theme": True,
        "image_keywords": ["dark forest", "moss", "eco technology"],
        "mask_color": "rgba(18,38,30,0.70)"
    }
}


# ============================================================
# THEME MANAGER
# ============================================================

class ThemeManager:
    """Manages theme selection and color derivation"""
    
    # Scene to theme mapping
    SCENE_THEME_MAP = {
        "work_report": ["ocean", "graphite"],
        "business_proposal": ["ocean", "sandstone", "twilight"],
        "teaching": ["forest", "ocean"],
        "thesis_defense": ["graphite", "forest"],
        "tech_keynote": ["deep_mineral", "volt", "mono"],
        "cultural": ["warm_retro", "vermillion"],
        "esg_sustainability": ["deep_forest", "forest"],
        "consumer_lifestyle": ["coral", "mint"],
        "healthcare": ["mint", "azure"],
        "saas_tech": ["azure", "volt"],
        "annual_event": ["ember", "volt"],
        "startup_pitch": ["volt", "deep_mineral"],
        "creative": ["twilight", "coral"],
        "general": ["ocean", "graphite"]
    }
    
    @classmethod
    def get_theme(cls, theme_name: str, accent_variant: str = "a") -> Dict:
        """
        Get complete theme configuration with derived colors.
        
        Args:
            theme_name: Name of the theme (e.g., "ocean")
            accent_variant: Accent color variant ("a", "b", or "c")
        
        Returns:
            Complete theme dict with colors, fonts, and metadata
        """
        if theme_name not in THEMES:
            theme_name = "ocean"  # Default fallback
        
        theme = THEMES[theme_name].copy()
        
        # Generate color scale from primary
        if theme.get("is_dark_theme"):
            # For dark themes, generate scale from background
            bg_color = theme.get("background_override", "#162235")
            scale = generate_color_scale(bg_color)
            # Override primary colors for text
            scale["primary_80"] = "#FFFFFF"
        else:
            scale = generate_color_scale(theme["primary"])
        
        theme["colors"] = scale
        
        # Add semantic colors
        theme["colors"]["background"] = theme.get("background_override", "#FFFFFF")
        theme["colors"]["surface"] = scale["primary_5"]
        theme["colors"]["surface_card"] = "#FFFFFF"
        theme["colors"]["text_primary"] = scale["primary_80"]
        theme["colors"]["text_secondary"] = scale["primary_60"]
        theme["colors"]["text_muted"] = scale["primary_40"]
        theme["colors"]["on_dark"] = "#FFFFFF"
        theme["colors"]["on_dark_secondary"] = "rgba(255,255,255,0.7)"
        theme["colors"]["border"] = scale["primary_10"]
        
        # Select accent variant
        accent_key = f"accent_{accent_variant}"
        theme["colors"]["accent"] = theme.get(accent_key, theme["accent_a"])
        theme["colors"]["on_accent"] = "#FFFFFF"
        
        return theme
    
    @classmethod
    def select_theme_for_scene(cls, scene: str) -> str:
        """Select appropriate theme for a scene"""
        scene_lower = scene.lower().replace(" ", "_").replace("-", "_")
        
        for key, themes in cls.SCENE_THEME_MAP.items():
            if key in scene_lower or scene_lower in key:
                return themes[0]
        
        return "ocean"  # Default
    
    @classmethod
    def create_custom_theme(
        cls,
        primary_color: str,
        accent_color: str,
        name: str = "custom"
    ) -> Dict:
        """
        Create a custom theme from primary and accent colors.
        
        Args:
            primary_color: Primary color hex (e.g., "#1B4A3A")
            accent_color: Accent color hex (e.g., "#D7A574")
            name: Theme name
        
        Returns:
            Complete theme configuration
        """
        # Generate color scale
        scale = generate_color_scale(primary_color)
        
        # Check accent saturation (should be ≤ 65%)
        h, s, l = hex_to_hsl(accent_color)
        if s > 65:
            # Reduce saturation
            accent_color = hsl_to_hex(h, 65, l)
        
        return {
            "name": name,
            "description": "Custom theme",
            "primary": primary_color,
            "accent_a": accent_color,
            "fonts": {
                "cjk_title": "Microsoft YaHei",
                "cjk_body": "Microsoft YaHei",
                "latin_title": "Gill Sans MT",
                "latin_body": "Corbel"
            },
            "colors": scale,
            "is_custom": True
        }


# ============================================================
# USAGE EXAMPLE
# ============================================================

if __name__ == "__main__":
    # Get Ocean theme with default accent
    theme = ThemeManager.get_theme("ocean")
    print(f"Ocean Theme Colors:")
    for key, value in theme["colors"].items():
        print(f"  {key}: {value}")
    
    print(f"\nAccent: {theme['colors']['accent']}")
    print(f"Fonts: {theme['fonts']}")
    
    # Create custom theme
    custom = ThemeManager.create_custom_theme("#4A2B6A", "#F5A623", "Purple Gold")
    print(f"\nCustom Theme: {custom['name']}")
    print(f"  Primary: {custom['primary']}")
    print(f"  Accent: {custom['accent_a']}")
