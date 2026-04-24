# PPTX Skill Package

## حزمة مهارة PPTX كاملة

هذه حزمة Python جاهزة للإنتاج لتوليد عروض PowerPoint احترافية من محتوى JSON منظم.

---

## 🚀 البدء السريع

```python
from pptx_skill_package import create_presentation, ThemeManager, SlideFactory

# إنشاء عرض تقديمي بسيط
theme = ThemeManager.get_theme("ocean")

# إنشاء شرائح
slides = [
    SlideFactory.cover_slide(
        title="Annual Report 2024",
        subtitle="Business Performance Overview",
        presenter="John Smith",
        date="December 2024"
    ),
    SlideFactory.content_bullets_slide(
        title="Key Achievements",
        bullets=[
            {"title": "Revenue Growth", "description": "+32% YoY"},
            {"title": "Market Expansion", "description": "5 new markets"}
        ]
    ),
    SlideFactory.closing_slide(thank_you_text="Thank You")
]

# تحويل إلى PPTX
from pptx_skill_package import PPTXConverter
converter = PPTXConverter(theme)
deck = {"title": "Report", "slides": [s.to_dict() for s in slides]}
converter.convert_deck(deck)
converter.save("output.pptx")
```

---

## 📁 هيكل الحزمة

```
pptx_skill_package/
├── __init__.py           # نقطة الدخول الرئيسية
├── slide_schema.py       # مخطط JSON للشرائح
├── theme_system.py       # نظام الثيمات والألوان
├── html_renderer.py      # محرك عرض HTML
├── pptx_converter.py     # محرك التحويل إلى PPTX
├── layout_algorithms.py  # خوارزميات التنسيق
└── skill_definition.py   # تعريف المهارة و System Prompt
```

---

## 🎨 الثيمات المتاحة

| الثيم | الوصف | الاستخدام |
|-------|-------|----------|
| Ocean | أزرق عميق، احترافي | تقارير العمل، عروض الأعمال |
| Graphite | رمادي حديث | منتجات تقنية، تقارير أسبوعية |
| Forest | أخضر طبيعي | تعليم، ESG، استدامة |
| Twilight | بنفسجي إبداعي | عروض إبداعية، تخطيط العلامة التجارية |
| Sandstone | رملي دافئ | استثمار، عقارات، فخامة |
| Deep Mineral | أزرق ليلي غامق | إطلاقات تقنية، لوحات بيانات |
| Volt | كهربائي داكن | شركات ناشئة، AI، تقنية |
| Coral | وردي دافئ | تسويق، منتجات استهلاكية |
| Mint | أخضر نعناعي | رعاية صحية، عافية |
| Azure | أزرق سماوي | SaaS، تقنية ذكاء اصطناعي |
| Ember | عنبري جريء | فعاليات سنوية، إطلاقات |

---

## 📐 أنواع الشرائح

### 1. Cover Slide
```python
SlideFactory.cover_slide(
    title="عنوان العرض",
    subtitle="العنوان الفرعي",
    presenter="المقدم",
    date="التاريخ",
    image_path="cover.jpg"  # اختياري
)
```

### 2. Content Slide with Bullets
```python
SlideFactory.content_bullets_slide(
    title="عنوان الصفحة",
    bullets=[
        {"title": "نقطة رئيسية", "description": "وصف تفصيلي"},
        {"title": "نقطة أخرى", "description": "وصف آخر"}
    ]
)
```

### 3. KPI Dashboard
```python
SlideFactory.kpi_slide(
    title="المؤشرات الرئيسية",
    metrics=[
        {"value": "$12.4M", "label": "الإيرادات"},
        {"value": "+32%", "label": "النمو"},
        {"value": "94%", "label": "تحقيق الهدف"}
    ]
)
```

---

## 🔧 دمج مع LLM

### استخدام System Prompt

```python
from pptx_skill_package import SYSTEM_PROMPT, FUNCTION_DEFINITION

import openai

response = openai.chat.completions.create(
    model="gpt-4",
    messages=[
        {"role": "system", "content": SYSTEM_PROMPT},
        {"role": "user", "content": "أنشئ عرض تقرير ربع سنوي"}
    ],
    functions=[FUNCTION_DEFINITION],
    function_call={"name": "create_presentation"}
)

deck_json = response.choices[0].message.function_call.arguments
```

### معالجة الإخراج

```python
import json
from pptx_skill_package import PPTXConverter, ThemeManager

# تحليل JSON من LLM
deck = json.loads(deck_json)

# الحصول على الثيم
theme = ThemeManager.get_theme(deck["theme"])

# التحويل والحفظ
converter = PPTXConverter(theme)
converter.convert_deck(deck)
converter.save("output.pptx")
```

---

## 📊 خوارزميات التنسيق

### حساب المساحة البيضاء

```python
from pptx_skill_package import WhiteSpaceCalculator

elements = [
    {"x": 48, "y": 56, "width": 624, "height": 100},
    {"x": 48, "y": 170, "width": 624, "height": 150}
]

bounds = WhiteSpaceCalculator.calculate_content_bounds(elements)
whitespace = WhiteSpaceCalculator.calculate_whitespace(bounds)
is_balanced, ratio = WhiteSpaceCalculator.check_vertical_balance(bounds)
```

### تحجيم النص التلقائي

```python
from pptx_skill_package import TextAutoScaler

font_size = TextAutoScaler.auto_scale_font_size(
    text="هذا نص طويل يحتاج لتقليل حجمه",
    max_width=300,  # pt
    initial_size=24,
    min_size=11
)
```

### ربط الصور

```python
from pptx_skill_package import ImageAnchoring

# حساب أبعاد الصورة لتغطية الحاوية
width, height, x, y = ImageAnchoring.calculate_cover_size(
    image_width=1920,
    image_height=1080,
    container_width=720,
    container_height=405
)
```

---

## ✅ التحقق من التخطيط

```python
from pptx_skill_package import LayoutValidator

slide = {
    "id": "content_1",
    "slide_type": "content",
    "background": {"type": "light"},
    "title_bar": {"title": "Very Long Title That Exceeds Recommended Length"},
    "content": [
        {
            "type": "bullet_list",
            "items": [
                {"title": "Point 1"},
                {"title": "Point 2"},
                # ... many more items
            ]
        }
    ]
}

result = LayoutValidator.validate_slide(slide)
print(result["warnings"])  # قائمة التحذيرات
print(result["errors"])    # قائمة الأخطاء
```

---

## 🎯 أفضل الممارسات

### 1. تنوع بصري
- لا تجعل شريحتين متتاليتين متشابهتين
- تنويع الخلفيات: فاتح، داكن، صورة
- استخدام أنماط بطاقات مختلفة

### 2. توزيع المحتوى
- ملء الشريحة قدر الإمكان
- تجنب المساحات البيضاء الكبيرة العشوائية
- موازنة المحتوى عمودياً

### 3. القيود الفنية
- أبعاد الشريحة: 720pt × 405pt
- أقصى عدد من نقاط القائمة: 6
- أقصى عدد من بطاقات KPI: 4
- أقل حجم خط: 11pt

---

## 📦 المتطلبات

```
python-pptx>=0.6.21
Pillow>=9.0.0
```

---

## 📄 الترخيص

هذه الحزمة مفتوحة المصدر ويمكن استخدامها وتعديلها بحرية.

---

## 🤝 المساهمة

نرحب بالمساهمات! يرجى:
1. Fork المشروع
2. إنشاء branch للميزة
3. تقديم Pull Request

---

## 📞 الدعم

للمساعدة والاستفسارات، يرجى فتح Issue في المستودع.
