"""
============================================================
LAYOUT ALGORITHMS - White Space, Auto-Scaling, Image Anchoring
============================================================

This module provides algorithms for:
- White space calculation and distribution
- Text auto-scaling
- Image anchoring and positioning
- Vertical balance checking
- Content density analysis

Author: Custom PPTX Skill Package
Version: 1.0.0
"""

from typing import Dict, List, Tuple, Optional
import math


# ============================================================
# CONSTANTS
# ============================================================

SLIDE_WIDTH = 720  # pt
SLIDE_HEIGHT = 405  # pt
MIN_MARGIN = 36  # pt
TITLE_BAR_HEIGHT = 56  # pt
MIN_FONT_SIZE = 11  # pt
MAX_FONT_SIZE = 72  # pt

# Character limits for different text types
CHAR_LIMITS = {
    "title": 60,
    "subtitle": 100,
    "body": 350,
    "bullet_title": 40,
    "bullet_desc": 80,
    "kpi_value": 12,
    "kpi_label": 30
}


# ============================================================
# WHITE SPACE CALCULATOR
# ============================================================

class WhiteSpaceCalculator:
    """Calculate and optimize white space distribution"""
    
    @staticmethod
    def calculate_content_bounds(elements: List[Dict]) -> Dict:
        """
        Calculate bounding box of all content elements.
        
        Args:
            elements: List of element dicts with x, y, width, height
        
        Returns:
            Dict with bounds: min_x, min_y, max_x, max_y, total_width, total_height
        """
        if not elements:
            return {
                "min_x": 0, "min_y": 0,
                "max_x": SLIDE_WIDTH, "max_y": SLIDE_HEIGHT,
                "total_width": 0, "total_height": 0
            }
        
        min_x = min(e.get("x", 0) for e in elements)
        min_y = min(e.get("y", 0) for e in elements)
        max_x = max(e.get("x", 0) + e.get("width", 0) for e in elements)
        max_y = max(e.get("y", 0) + e.get("height", 0) for e in elements)
        
        return {
            "min_x": min_x,
            "min_y": min_y,
            "max_x": max_x,
            "max_y": max_y,
            "total_width": max_x - min_x,
            "total_height": max_y - min_y
        }
    
    @staticmethod
    def calculate_whitespace(
        content_bounds: Dict,
        slide_width: int = SLIDE_WIDTH,
        slide_height: int = SLIDE_HEIGHT
    ) -> Dict:
        """
        Calculate white space distribution.
        
        Returns:
            Dict with top, bottom, left, right margins and percentages
        """
        top_ws = content_bounds["min_y"]
        bottom_ws = slide_height - content_bounds["max_y"]
        left_ws = content_bounds["min_x"]
        right_ws = slide_width - content_bounds["max_x"]
        
        total_ws = (top_ws + bottom_ws + left_ws + right_ws)
        slide_area = slide_width * slide_height
        
        return {
            "top": top_ws,
            "bottom": bottom_ws,
            "left": left_ws,
            "right": right_ws,
            "top_pct": (top_ws / slide_height) * 100,
            "bottom_pct": (bottom_ws / slide_height) * 100,
            "left_pct": (left_ws / slide_width) * 100,
            "right_pct": (right_ws / slide_width) * 100,
            "total_whitespace": total_ws,
            "whitespace_pct": (total_ws / (slide_width * 2 + slide_height * 2)) * 100
        }
    
    @staticmethod
    def check_vertical_balance(content_bounds: Dict, threshold: float = 0.55) -> Tuple[bool, float]:
        """
        Check if content is vertically balanced.
        
        Args:
            content_bounds: Output from calculate_content_bounds
            threshold: Maximum allowed ratio of content in top portion (default 55%)
        
        Returns:
            Tuple of (is_balanced, top_content_ratio)
        """
        content_center = (content_bounds["min_y"] + content_bounds["max_y"]) / 2
        slide_center = SLIDE_HEIGHT / 2
        
        # Calculate how much content is in top half
        if content_bounds["total_height"] == 0:
            return True, 0.5
        
        top_content_ratio = min(1.0, content_center / SLIDE_HEIGHT)
        
        is_balanced = top_content_ratio <= threshold
        
        return is_balanced, top_content_ratio
    
    @staticmethod
    def optimize_whitespace(
        elements: List[Dict],
        target_balance: float = 0.5
    ) -> List[Dict]:
        """
        Optimize element positions for better white space distribution.
        
        Returns:
            Updated list of elements with adjusted positions
        """
        if not elements:
            return elements
        
        bounds = WhiteSpaceCalculator.calculate_content_bounds(elements)
        is_balanced, ratio = WhiteSpaceCalculator.check_vertical_balance(bounds)
        
        if is_balanced:
            return elements
        
        # Calculate vertical shift needed
        content_center = (bounds["min_y"] + bounds["max_y"]) / 2
        target_center = SLIDE_HEIGHT * target_balance
        shift = target_center - content_center
        
        # Apply shift to all elements
        updated_elements = []
        for elem in elements:
            new_elem = elem.copy()
            new_elem["y"] = max(0, elem.get("y", 0) + shift)
            updated_elements.append(new_elem)
        
        return updated_elements


# ============================================================
# TEXT AUTO-SCALING
# ============================================================

class TextAutoScaler:
    """Auto-scale text to fit available space"""
    
    @staticmethod
    def estimate_text_width(text: str, font_size: int) -> int:
        """
        Estimate text width in points.
        
        Rules:
        - CJK characters: ~font_size
        - Latin lowercase: ~font_size * 0.45
        - Latin uppercase: ~font_size * 0.6
        - Numbers: ~font_size * 0.55
        - Spaces: ~font_size * 0.25
        """
        width = 0
        for char in text:
            if '\u4e00' <= char <= '\u9fff':  # CJK
                width += font_size
            elif char.isupper():
                width += font_size * 0.6
            elif char.islower():
                width += font_size * 0.45
            elif char.isdigit():
                width += font_size * 0.55
            elif char == ' ':
                width += font_size * 0.25
            else:
                width += font_size * 0.4
        
        return int(width)
    
    @staticmethod
    def estimate_text_height(text: str, font_size: int, line_height: float, max_width: int) -> int:
        """
        Estimate text height considering line wrapping.
        
        Args:
            text: Text content
            font_size: Font size in points
            line_height: Line height multiplier
            max_width: Maximum available width in points
        
        Returns:
            Estimated height in points
        """
        estimated_width = TextAutoScaler.estimate_text_width(text, font_size)
        
        # Calculate number of lines needed
        num_lines = max(1, math.ceil(estimated_width / max_width))
        
        # Account for actual line breaks in text
        num_lines += text.count('\n')
        
        return int(num_lines * font_size * line_height)
    
    @staticmethod
    def auto_scale_font_size(
        text: str,
        max_width: int,
        initial_size: int,
        min_size: int = MIN_FONT_SIZE,
        max_size: int = MAX_FONT_SIZE
    ) -> int:
        """
        Auto-scale font size to fit text in available width.
        
        Args:
            text: Text content
            max_width: Maximum available width in points
            initial_size: Starting font size
            min_size: Minimum allowed font size
            max_size: Maximum allowed font size
        
        Returns:
            Optimal font size
        """
        font_size = min(initial_size, max_size)
        
        while font_size >= min_size:
            estimated_width = TextAutoScaler.estimate_text_width(text, font_size)
            if estimated_width <= max_width:
                return font_size
            font_size -= 1
        
        return min_size
    
    @staticmethod
    def auto_scale_for_height(
        text: str,
        max_width: int,
        max_height: int,
        initial_size: int,
        line_height: float = 1.5,
        min_size: int = MIN_FONT_SIZE
    ) -> int:
        """
        Auto-scale font size to fit text in available area.
        
        Args:
            text: Text content
            max_width: Maximum available width
            max_height: Maximum available height
            initial_size: Starting font size
            line_height: Line height multiplier
            min_size: Minimum allowed font size
        
        Returns:
            Optimal font size
        """
        font_size = initial_size
        
        while font_size >= min_size:
            estimated_height = TextAutoScaler.estimate_text_height(
                text, font_size, line_height, max_width
            )
            if estimated_height <= max_height:
                return font_size
            font_size -= 1
        
        return min_size
    
    @staticmethod
    def truncate_text(
        text: str,
        max_chars: int,
        ellipsis: str = "..."
    ) -> str:
        """
        Truncate text to maximum characters with ellipsis.
        
        Args:
            text: Original text
            max_chars: Maximum character count
            ellipsis: Ellipsis string to append
        
        Returns:
            Truncated text
        """
        if len(text) <= max_chars:
            return text
        
        return text[:max_chars - len(ellipsis)] + ellipsis


# ============================================================
# IMAGE ANCHORING
# ============================================================

class ImageAnchoring:
    """Handle image positioning and sizing"""
    
    @staticmethod
    def calculate_cover_size(
        image_width: int,
        image_height: int,
        container_width: int,
        container_height: int
    ) -> Tuple[int, int, int, int]:
        """
        Calculate 'cover' style positioning for an image.
        
        Returns:
            Tuple of (width, height, x_offset, y_offset)
        """
        # Calculate scale to cover container
        width_ratio = container_width / image_width
        height_ratio = container_height / image_height
        scale = max(width_ratio, height_ratio)
        
        # Calculate new dimensions
        new_width = int(image_width * scale)
        new_height = int(image_height * scale)
        
        # Center the image
        x_offset = (container_width - new_width) // 2
        y_offset = (container_height - new_height) // 2
        
        return new_width, new_height, x_offset, y_offset
    
    @staticmethod
    def calculate_contain_size(
        image_width: int,
        image_height: int,
        container_width: int,
        container_height: int
    ) -> Tuple[int, int, int, int]:
        """
        Calculate 'contain' style positioning for an image.
        
        Returns:
            Tuple of (width, height, x_offset, y_offset)
        """
        # Calculate scale to fit inside container
        width_ratio = container_width / image_width
        height_ratio = container_height / image_height
        scale = min(width_ratio, height_ratio)
        
        # Calculate new dimensions
        new_width = int(image_width * scale)
        new_height = int(image_height * scale)
        
        # Center the image
        x_offset = (container_width - new_width) // 2
        y_offset = (container_height - new_height) // 2
        
        return new_width, new_height, x_offset, y_offset
    
    @staticmethod
    def calculate_aspect_ratio(width: int, height: int) -> Tuple[int, int]:
        """
        Calculate simplified aspect ratio.
        
        Returns:
            Tuple of (width_ratio, height_ratio) in simplest form
        """
        gcd = math.gcd(width, height)
        return width // gcd, height // gcd


# ============================================================
# CONTENT DENSITY ANALYZER
# ============================================================

class ContentDensityAnalyzer:
    """Analyze content density and provide recommendations"""
    
    @staticmethod
    def calculate_character_density(text: str) -> Dict:
        """
        Calculate character density metrics.
        
        Returns:
            Dict with total_chars, cjk_chars, latin_chars, density_ratio
        """
        cjk_count = sum(1 for c in text if '\u4e00' <= c <= '\u9fff')
        latin_count = sum(1 for c in text if c.isalpha() and not ('\u4e00' <= c <= '\u9fff'))
        total = len(text)
        
        return {
            "total_chars": total,
            "cjk_chars": cjk_count,
            "latin_chars": latin_count,
            "other_chars": total - cjk_count - latin_count,
            "cjk_ratio": cjk_count / total if total > 0 else 0
        }
    
    @staticmethod
    def check_density_limits(
        text: str,
        text_type: str = "body"
    ) -> Tuple[bool, str]:
        """
        Check if text exceeds recommended density limits.
        
        Args:
            text: Text content
            text_type: Type of text (title, body, etc.)
        
        Returns:
            Tuple of (is_ok, warning_message)
        """
        limit = CHAR_LIMITS.get(text_type, CHAR_LIMITS["body"])
        
        if len(text) > limit:
            return False, f"Text exceeds recommended {limit} characters for {text_type} ({len(text)} chars)"
        
        return True, ""
    
    @staticmethod
    def analyze_slide_density(elements: List[Dict]) -> Dict:
        """
        Analyze overall slide density.
        
        Returns:
            Dict with density metrics and recommendations
        """
        total_text = ""
        total_elements = len(elements)
        
        for elem in elements:
            if "text" in elem:
                total_text += elem["text"]
        
        density = ContentDensityAnalyzer.calculate_character_density(total_text)
        
        # Calculate area usage
        bounds = WhiteSpaceCalculator.calculate_content_bounds(elements)
        content_area = bounds["total_width"] * bounds["total_height"]
        slide_area = SLIDE_WIDTH * SLIDE_HEIGHT
        area_usage_pct = (content_area / slide_area) * 100
        
        # Determine density level
        if area_usage_pct < 40:
            density_level = "low"
            recommendation = "Consider adding more content or increasing font sizes"
        elif area_usage_pct > 80:
            density_level = "high"
            recommendation = "Consider splitting into multiple slides or reducing content"
        else:
            density_level = "optimal"
            recommendation = "Content density is well balanced"
        
        return {
            "density_level": density_level,
            "area_usage_pct": area_usage_pct,
            "total_elements": total_elements,
            "character_metrics": density,
            "recommendation": recommendation
        }


# ============================================================
# LAYOUT VALIDATOR
# ============================================================

class LayoutValidator:
    """Validate layout against design rules"""
    
    @staticmethod
    def validate_slide(slide: Dict) -> Dict:
        """
        Validate a slide against all layout rules.
        
        Returns:
            Dict with validation results
        """
        warnings = []
        errors = []
        
        # Check background
        bg = slide.get("background", {})
        bg_type = bg.get("type", "light")
        
        if bg_type == "image":
            img = bg.get("image", {})
            if not img.get("src"):
                errors.append("Image background specified but no image source provided")
        
        # Check content
        content = slide.get("content", [])
        title_bar = slide.get("title_bar")
        
        if not content and not slide.get("columns"):
            warnings.append("Slide has no content")
        
        # Check title bar
        if title_bar:
            title = title_bar.get("title", "")
            if len(title) > CHAR_LIMITS["title"]:
                warnings.append(f"Title exceeds recommended length ({len(title)} chars)")
        
        # Check for minimum content
        if content:
            for item in content:
                item_type = item.get("type", "text_block")
                
                if item_type == "bullet_list":
                    items = item.get("items", [])
                    if len(items) > 6:
                        warnings.append(f"Too many bullet points ({len(items)}). Consider splitting.")
                    
                    for bullet in items:
                        title = bullet.get("title", "")
                        desc = bullet.get("description", "")
                        
                        if len(title) > CHAR_LIMITS["bullet_title"]:
                            warnings.append(f"Bullet title too long: '{title[:30]}...'")
                        
                        if len(desc) > CHAR_LIMITS["bullet_desc"]:
                            warnings.append(f"Bullet description too long")
                
                elif item_type == "kpi_row":
                    cards = item.get("cards", [])
                    if len(cards) > 4:
                        warnings.append(f"Too many KPI cards ({len(cards)}). Maximum 4 recommended.")
        
        return {
            "is_valid": len(errors) == 0,
            "errors": errors,
            "warnings": warnings,
            "slide_id": slide.get("id", "unknown")
        }
    
    @staticmethod
    def validate_deck(deck: Dict) -> Dict:
        """
        Validate entire deck.
        
        Returns:
            Dict with validation results for all slides
        """
        results = []
        total_warnings = 0
        total_errors = 0
        
        for slide in deck.get("slides", []):
            result = LayoutValidator.validate_slide(slide)
            results.append(result)
            total_warnings += len(result["warnings"])
            total_errors += len(result["errors"])
        
        return {
            "is_valid": total_errors == 0,
            "total_slides": len(deck.get("slides", [])),
            "total_warnings": total_warnings,
            "total_errors": total_errors,
            "slide_results": results
        }


# ============================================================
# EXAMPLE USAGE
# ============================================================

if __name__ == "__main__":
    # Test white space calculation
    elements = [
        {"x": 48, "y": 56, "width": 624, "height": 100},
        {"x": 48, "y": 170, "width": 624, "height": 150}
    ]
    
    bounds = WhiteSpaceCalculator.calculate_content_bounds(elements)
    ws = WhiteSpaceCalculator.calculate_whitespace(bounds)
    is_balanced, ratio = WhiteSpaceCalculator.check_vertical_balance(bounds)
    
    print(f"Content bounds: {bounds}")
    print(f"White space: {ws}")
    print(f"Vertically balanced: {is_balanced} (ratio: {ratio:.2f})")
    
    # Test text auto-scaling
    text = "这是一段测试文本 This is test text 12345"
    font_size = TextAutoScaler.auto_scale_font_size(text, 300, 24)
    print(f"\nAuto-scaled font size: {font_size}pt")
    
    # Test image anchoring
    img_w, img_h, x, y = ImageAnchoring.calculate_cover_size(1920, 1080, 720, 405)
    print(f"\nCover image: {img_w}x{img_h} at ({x}, {y})")
