# -*- coding: utf-8 -*-
"""
إنشاء عرض PowerPoint عربي آليًا باستخدام python-pptx

التثبيت:
    pip install python-pptx pillow matplotlib

التشغيل:
    python python_pptx_auto_deck.py

المخرجات:
    output/automatic_arabic_deck.pptx
    output/assets/        صور وأيقونات ورسوم مولدة تلقائيًا

ملاحظة:
    python-pptx لا ينشئ نصوصًا من اليمين إلى اليسار بشكل كامل عبر API عامة.
    لذلك نضيف RTL عبر XML الداخلي، ونستخدم محاذاة يمين وخطوطًا عربية مناسبة.
"""

from __future__ import annotations

import os
import re
import math
import hashlib
from pathlib import Path
from typing import Dict, List, Any, Tuple

from PIL import Image, ImageDraw, ImageFont
import matplotlib.pyplot as plt
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN, MSO_AUTO_SIZE
from pptx.enum.shapes import MSO_SHAPE
from pptx.dml.color import RGBColor
from pptx.oxml.xmlchemy import OxmlElement
from pptx.oxml.ns import qn


# -----------------------------------------------------------------------------
# 1) إعدادات عامة
# -----------------------------------------------------------------------------

OUT_DIR = Path("output")
ASSET_DIR = OUT_DIR / "assets"
OUT_DIR.mkdir(exist_ok=True)
ASSET_DIR.mkdir(exist_ok=True)

OUTPUT_PPTX = OUT_DIR / "automatic_arabic_deck.pptx"

# أبعاد PowerPoint القياسية 16:9
SLIDE_W = 13.333
SLIDE_H = 7.5

COLORS = {
    "navy": "102A43",
    "blue": "2F80ED",
    "cyan": "56CCF2",
    "orange": "F2994A",
    "yellow": "F2C94C",
    "green": "27AE60",
    "red": "EB5757",
    "white": "FFFFFF",
    "light": "F4F7FB",
    "muted": "627D98",
    "dark": "243B53",
    "border": "D9E2EC",
}

FONT_AR = "Arial"
FONT_MONO = "Consolas"


# -----------------------------------------------------------------------------
# 2) أدوات مساعدة للألوان والنصوص وRTL
# -----------------------------------------------------------------------------

def rgb(hex_color: str) -> RGBColor:
    hex_color = hex_color.replace("#", "")
    return RGBColor(int(hex_color[0:2], 16), int(hex_color[2:4], 16), int(hex_color[4:6], 16))


def set_cell_or_shape_fill(shape, hex_color: str, transparency: int = 0):
    fill = shape.fill
    fill.solid()
    fill.fore_color.rgb = rgb(hex_color)
    if transparency:
        # transparency 0..100 is represented as alpha in XML
        solid_fill = fill._xPr.solidFill
        srgb = solid_fill.srgbClr
        alpha = OxmlElement("a:alpha")
        alpha.set("val", str(max(0, min(100000, (100 - transparency) * 1000))))
        srgb.append(alpha)


def set_shape_line(shape, hex_color: str, width_pt: float = 1.0):
    shape.line.color.rgb = rgb(hex_color)
    shape.line.width = Pt(width_pt)


def set_rtl(paragraph):
    """تفعيل RTL على مستوى فقرة PowerPoint عبر XML الداخلي."""
    pPr = paragraph._p.get_or_add_pPr()
    rtl = pPr.find(qn("a:rtl"))
    if rtl is None:
        rtl = OxmlElement("a:rtl")
        pPr.append(rtl)
    rtl.set("val", "1")


def set_run_font(run, size: int, color: str = "243B53", bold: bool = False,
                 font_name: str = FONT_AR):
    run.font.name = font_name
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = rgb(color)


def add_textbox(slide, x, y, w, h, text: str, size=20, color="243B53",
                bold=False, align=PP_ALIGN.RIGHT, font=FONT_AR,
                margin=0.06, rtl=True):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.margin_left = Inches(margin)
    tf.margin_right = Inches(margin)
    tf.margin_top = Inches(margin)
    tf.margin_bottom = Inches(margin)
    tf.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE

    p = tf.paragraphs[0]
    p.alignment = align
    if rtl:
        set_rtl(p)
    run = p.add_run()
    run.text = text
    set_run_font(run, size, color, bold, font)
    return box


def add_bullets(slide, x, y, w, h, bullets: List[str], size=17,
                color="243B53", accent="2F80ED"):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.margin_left = Inches(0.08)
    tf.margin_right = Inches(0.08)
    tf.margin_top = Inches(0.06)
    tf.margin_bottom = Inches(0.06)
    tf.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE

    for index, item in enumerate(bullets):
        p = tf.paragraphs[0] if index == 0 else tf.add_paragraph()
        p.alignment = PP_ALIGN.RIGHT
        p.space_after = Pt(8)
        set_rtl(p)
        run = p.add_run()
        run.text = f"• {item}"
        set_run_font(run, size, color, False, FONT_AR)
    return box


def add_title(slide, title: str, subtitle: str | None = None, number: int | None = None):
    add_textbox(slide, 0.65, 0.35, 10.7, 0.62, title, size=27,
                color=COLORS["navy"], bold=True)
    if subtitle:
        add_textbox(slide, 0.68, 0.98, 10.6, 0.42, subtitle, size=13,
                    color=COLORS["muted"])
    if number is not None:
        add_textbox(slide, 12.15, 0.42, 0.5, 0.35, str(number), size=12,
                    color=COLORS["blue"], bold=True, align=PP_ALIGN.CENTER)


def add_background(slide, color="F4F7FB"):
    bg = slide.background
    bg.fill.solid()
    bg.fill.fore_color.rgb = rgb(color)


def add_footer(slide, text="الإنشاء البرمجي للعروض — python-pptx"):
    add_textbox(slide, 0.55, 7.12, 8.5, 0.18, text, size=8,
                color=COLORS["muted"])


def rounded_card(slide, x, y, w, h, fill="FFFFFF", line="D9E2EC", radius_shape=MSO_SHAPE.ROUNDED_RECTANGLE):
    shape = slide.shapes.add_shape(radius_shape, Inches(x), Inches(y), Inches(w), Inches(h))
    set_cell_or_shape_fill(shape, fill)
    set_shape_line(shape, line, 0.8)
    return shape


# -----------------------------------------------------------------------------
# 3) الأيقونات والصور والرسوم: إنشاء محلي قابل للتكرار
# -----------------------------------------------------------------------------

ICON_COLORS = {
    "code": COLORS["blue"],
    "design": COLORS["orange"],
    "image": COLORS["cyan"],
    "chart": COLORS["green"],
    "export": COLORS["red"],
    "content": COLORS["yellow"],
}


def get_font(size: int):
    candidates = [
        "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
        "/usr/share/fonts/truetype/liberation2/LiberationSans-Regular.ttf",
    ]
    for path in candidates:
        if os.path.exists(path):
            return ImageFont.truetype(path, size)
    return ImageFont.load_default()


def make_icon(kind: str, label: str) -> Path:
    """إنشاء أيقونة PNG بسيطة من نوع المحتوى عند عدم توفر مكتبة أيقونات خارجية."""
    digest = hashlib.md5(f"{kind}-{label}".encode("utf-8")).hexdigest()[:8]
    path = ASSET_DIR / f"icon_{kind}_{digest}.png"
    if path.exists():
        return path

    img = Image.new("RGBA", (512, 512), (255, 255, 255, 0))
    draw = ImageDraw.Draw(img)
    color = tuple(int(ICON_COLORS.get(kind, COLORS["blue"])[i:i+2], 16) for i in (0, 2, 4))
    draw.rounded_rectangle((28, 28, 484, 484), radius=76, fill=color + (255,))
    white = (255, 255, 255, 255)

    if kind == "code":
        draw.rectangle((98, 145, 414, 367), outline=white, width=18)
        draw.line((150, 220, 220, 280, 150, 340), fill=white, width=18, joint="curve")
        draw.line((362, 220, 292, 280, 362, 340), fill=white, width=18, joint="curve")
    elif kind == "chart":
        draw.line((105, 390, 105, 125), fill=white, width=18)
        draw.line((105, 390, 420, 390), fill=white, width=18)
        for x, height in [(155, 135), (235, 210), (315, 285)]:
            draw.rounded_rectangle((x, 390-height, x+48, 390), radius=12, fill=white)
    elif kind == "image":
        draw.rectangle((98, 112, 414, 400), outline=white, width=18)
        draw.ellipse((150, 165, 220, 235), fill=white)
        draw.polygon([(120, 365), (230, 255), (292, 317), (340, 265), (400, 365)], fill=white)
    elif kind == "export":
        draw.rectangle((118, 105, 394, 345), outline=white, width=18)
        draw.line((160, 385, 352, 385), fill=white, width=18)
        draw.line((256, 175, 256, 450), fill=white, width=18)
        draw.polygon([(190, 390), (322, 390), (256, 465)], fill=white)
    elif kind == "design":
        draw.rectangle((105, 125, 407, 390), outline=white, width=18)
        draw.line((145, 205, 365, 205), fill=white, width=15)
        draw.line((145, 265, 300, 265), fill=white, width=15)
        draw.line((145, 325, 350, 325), fill=white, width=15)
    else:
        draw.ellipse((132, 132, 380, 380), outline=white, width=18)
        draw.line((256, 170, 256, 342), fill=white, width=18)
        draw.line((170, 256, 342, 256), fill=white, width=18)

    img.save(path)
    return path


def make_placeholder_image(prompt: str, aspect=(800, 500)) -> Path:
    """إنشاء صورة توضيحية محلية عند عدم وجود صورة فعلية."""
    digest = hashlib.md5(prompt.encode("utf-8")).hexdigest()[:8]
    path = ASSET_DIR / f"visual_{digest}.png"
    if path.exists():
        return path

    w, h = aspect
    img = Image.new("RGB", (w, h), "#102A43")
    draw = ImageDraw.Draw(img)
    # خلفية شبكية تقنية
    for x in range(0, w, 40):
        draw.line((x, 0, x, h), fill="#173F5F", width=1)
    for y in range(0, h, 40):
        draw.line((0, y, w, y), fill="#173F5F", width=1)
    draw.rounded_rectangle((50, 50, w-50, h-50), radius=30, outline="#56CCF2", width=5)
    draw.ellipse((w//2-90, h//2-90, w//2+90, h//2+90), fill="#2F80ED", outline="#F2994A", width=12)
    draw.text((w//2-100, h//2-18), "AUTO", fill="white", font=get_font(36))
    draw.text((50, h-95), "Generated visual", fill="#D9E2EC", font=get_font(24))
    img.save(path)
    return path


def make_chart(kind="bar") -> Path:
    path = ASSET_DIR / f"chart_{kind}.png"
    if path.exists():
        return path

    plt.figure(figsize=(8, 4.5), dpi=160)
    if kind == "bar":
        labels = ["تحليل", "تصميم", "مرئيات", "تصدير"]
        values = [92, 78, 88, 96]
        bars = plt.bar(labels, values, color=["#2F80ED", "#F2994A", "#56CCF2", "#27AE60"])
        plt.ylim(0, 100)
        plt.ylabel("نسبة الاكتمال")
        for bar, value in zip(bars, values):
            plt.text(bar.get_x() + bar.get_width()/2, value + 2, str(value), ha="center")
    else:
        labels = ["نص", "صور", "أيقونات", "بيانات"]
        values = [35, 30, 20, 15]
        plt.pie(values, labels=labels, autopct="%1.0f%%", colors=["#102A43", "#2F80ED", "#F2994A", "#56CCF2"])
    plt.title("مثال رسم مولد برمجيًا")
    plt.tight_layout()
    plt.savefig(path, transparent=False, facecolor="white")
    plt.close()
    return path


def choose_visual(slide_data: Dict[str, Any]) -> Tuple[str, Path]:
    """اختيار مرئي بناءً على الكلمات المفتاحية في عنوان ومحتوى الشريحة."""
    text = " ".join([
        slide_data.get("title", ""),
        slide_data.get("summary", ""),
        " ".join(slide_data.get("keywords", [])),
    ]).lower()

    if any(k in text for k in ["رسم", "مخطط", "chart", "بياني"]):
        return "chart", make_chart("bar")
    if any(k in text for k in ["تصدير", "powerpoint", "pptx", "ملف"]):
        return "export", make_icon("export", slide_data["title"])
    if any(k in text for k in ["كود", "برمجي", "python", "json"]):
        return "code", make_icon("code", slide_data["title"])
    if any(k in text for k in ["لون", "تخطيط", "تصميم", "ترتيب"]):
        return "design", make_icon("design", slide_data["title"])
    if any(k in text for k in ["صورة", "رمز", "مرئيات", "visual"]):
        return "image", make_placeholder_image(slide_data["title"])
    return "content", make_icon("content", slide_data["title"])


# -----------------------------------------------------------------------------
# 4) منطق التخطيط
# -----------------------------------------------------------------------------

def add_visual_panel(slide, visual_path: Path, kind: str, x=8.05, y=1.65, w=4.55, h=4.5):
    card = rounded_card(slide, x, y, w, h, fill="FFFFFF", line=COLORS["border"])
    slide.shapes.add_picture(str(visual_path), Inches(x+0.18), Inches(y+0.18), width=Inches(w-0.36), height=Inches(h-0.36))
    # شريط تصنيف صغير
    label = {"chart": "رسم بياني", "code": "كود", "image": "مرئي", "export": "تصدير", "design": "تخطيط", "content": "محتوى"}.get(kind, "مرئي")
    tag = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x+0.28), Inches(y+0.28), Inches(1.15), Inches(0.34))
    set_cell_or_shape_fill(tag, COLORS["navy"])
    set_shape_line(tag, COLORS["navy"], 0)
    add_textbox(slide, x+0.30, y+0.29, 1.1, 0.25, label, size=9,
                color=COLORS["white"], bold=True, align=PP_ALIGN.CENTER)
    return card


def add_code_block(slide, x, y, w, h, code: str, title="مثال برمجي"):
    card = rounded_card(slide, x, y, w, h, fill="102A43", line="102A43")
    add_textbox(slide, x+0.22, y+0.14, w-0.44, 0.28, title,
                size=11, color="56CCF2", bold=True)
    box = slide.shapes.add_textbox(Inches(x+0.22), Inches(y+0.52), Inches(w-0.44), Inches(h-0.65))
    tf = box.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = Inches(0.02)
    tf.margin_top = tf.margin_bottom = Inches(0.02)
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.LEFT
    run = p.add_run()
    run.text = code
    set_run_font(run, 10, "FFFFFF", False, FONT_MONO)
    return card


def add_pipeline(slide, steps: List[str], x=0.8, y=2.0, w=11.8):
    step_w = w / len(steps) - 0.14
    for i, step in enumerate(steps):
        sx = x + i * (step_w + 0.14)
        card = rounded_card(slide, sx, y, step_w, 2.0, fill="FFFFFF", line=COLORS["border"])
        circle = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(sx+step_w/2-0.28), Inches(y+0.25), Inches(0.56), Inches(0.56))
        set_cell_or_shape_fill(circle, COLORS["blue"] if i % 2 == 0 else COLORS["orange"])
        set_shape_line(circle, COLORS["white"], 1)
        add_textbox(slide, sx+step_w/2-0.2, y+0.39, 0.4, 0.22, str(i+1), size=11, color="FFFFFF", bold=True, align=PP_ALIGN.CENTER)
        add_textbox(slide, sx+0.1, y+0.95, step_w-0.2, 0.5, step, size=14, color=COLORS["navy"], bold=True, align=PP_ALIGN.CENTER)
        if i < len(steps)-1:
            arrow = slide.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(sx+step_w+0.015), Inches(y+0.86), Inches(0.12), Inches(0.3))
            set_cell_or_shape_fill(arrow, COLORS["orange"])
            set_shape_line(arrow, COLORS["orange"], 0)


# -----------------------------------------------------------------------------
# 5) نموذج المحتوى: يمكن استبداله بملف JSON أو مصدر قاعدة بيانات
# -----------------------------------------------------------------------------

DECK_CONTENT: List[Dict[str, Any]] = [
    {
        "type": "cover",
        "title": "الإنشاء البرمجي للعروض والرسوم",
        "subtitle": "من المحتوى الخام إلى ملف PowerPoint قابل للتحرير",
    },
    {
        "title": "الصورة الكبيرة: خط أنابيب الإنشاء",
        "summary": "المراحل الأساسية التي يمر بها أي عرض مولد آليًا.",
        "keywords": ["تخطيط", "تصميم", "برمجي"],
        "bullets": ["تحليل المحتوى", "بناء مخطط الشرائح", "تطبيق نظام التصميم", "اختيار الصور والرموز", "إنشاء الرسوم", "التصدير والفحص"],
    },
    {
        "title": "نمذجة المحتوى وتقسيمه إلى شرائح",
        "summary": "نحوّل الفكرة إلى بيانات منظمة كي يصبح ترتيبها آليًا.",
        "keywords": ["JSON", "كود", "محتوى"],
        "bullets": ["كل شريحة كائن مستقل", "العنوان والملخص يحددان الرسالة", "الكلمات المفتاحية تقود اختيار المرئي", "النوع يحدد التخطيط المناسب"],
        "code": '{\n  "title": "...',
    },
    {
        "title": "محرك التخطيط وترتيب العناصر",
        "summary": "نستخدم شبكة ثابتة وقيودًا لمنع التداخل وضمان الاتساق.",
        "keywords": ["تخطيط", "ترتيب", "RTL"],
        "bullets": ["شبكة 12 عمودًا", "عنوان ثابت في الأعلى", "نص يسار/يمين حسب RTL", "مرئي مستقل لكل شريحة", "هوامش ومسافات موحّدة"],
    },
    {
        "title": "اختيار الصور والرموز تلقائيًا",
        "summary": "يبحث النظام عن الكلمات المفتاحية ثم يختار أيقونة أو صورة مناسبة.",
        "keywords": ["صور", "رموز", "مرئيات", "image"],
        "bullets": ["تحليل العنوان والملخص", "مطابقة الكلمات مع قاموس مرئيات", "إنشاء صورة بديلة عند غياب الأصل", "الحفاظ على أسلوب بصري موحّد"],
    },
    {
        "title": "الألوان والخطوط وقابلية القراءة",
        "summary": "نعرّف Design Tokens مرة واحدة ثم نعيد استخدامها في كامل العرض.",
        "keywords": ["لون", "تصميم", "تخطيط"],
        "bullets": ["لوحة ألوان مركزية", "لون أساسي ولون إبراز", "خط عربي واضح", "تباين مرتفع", "أحجام نص متدرجة"],
    },
    {
        "title": "إنشاء الرسوم البيانية والمخططات",
        "summary": "البيانات تُرسم أولًا كصورة عالية الدقة ثم تُدرج في الشريحة.",
        "keywords": ["رسم", "مخطط", "chart"],
        "bullets": ["اختر الرسم حسب نوع البيانات", "أضف عناوين ومحاور واضحة", "استخدم ألوان النظام", "احفظ PNG بدقة مناسبة"],
    },
    {
        "title": "مثال برمجي متكامل لبناء شريحة",
        "summary": "الوظائف الرئيسية: إنشاء العرض، إضافة الشريحة، إدراج المرئي، ثم الحفظ.",
        "keywords": ["كود", "Python", "برمجي"],
        "code": 'prs = Presentation()\nslide = prs.slides.add_slide(layout)\nslide.shapes.add_picture(path, x, y)\nprs.save("deck.pptx")',
        "bullets": ["Presentation() ينشئ الحاوية", "add_slide() ينشئ صفحة", "add_picture() يدرج صورة", "save() يخرج ملف PPTX"],
    },
    {
        "title": "التجميع والتصدير إلى PowerPoint",
        "summary": "قبل التسليم نراجع العناصر ثم نحفظ الملف النهائي.",
        "keywords": ["تصدير", "PowerPoint", "PPTX", "ملف"],
        "bullets": ["فحص الأبعاد والتداخل", "التأكد من وجود الصور", "فحص RTL والخطوط", "ضغط الصور عند الحاجة", "حفظ نسخة نهائية"],
    },
    {
        "title": "الخلاصة: اجعل النظام يفهم المحتوى أولًا",
        "summary": "أفضل نتيجة تأتي من فصل المحتوى عن التصميم والمرئيات.",
        "keywords": ["محتوى", "تصميم", "مرئيات", "تصدير"],
        "bullets": ["نمذج المحتوى قبل الرسم", "اجعل التخطيط قائمًا على قواعد", "اربط الكلمات بالصور والرموز", "أضف مرحلة فحص قبل التصدير"],
    },
]


# -----------------------------------------------------------------------------
# 6) بناء الشرائح
# -----------------------------------------------------------------------------

def build_deck(content: List[Dict[str, Any]], output_path: Path):
    prs = Presentation()
    prs.slide_width = Inches(SLIDE_W)
    prs.slide_height = Inches(SLIDE_H)

    blank_layout = prs.slide_layouts[6]

    for index, data in enumerate(content, start=1):
        slide = prs.slides.add_slide(blank_layout)

        # الغلاف
        if data.get("type") == "cover":
            add_background(slide, COLORS["navy"])
            # خلفية زخرفية
            for cx, cy, r, color in [(10.9, 1.0, 1.4, "2F80ED"), (12.2, 5.8, 1.9, "F2994A"), (9.8, 6.5, 1.0, "56CCF2")]:
                oval = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(cx-r), Inches(cy-r), Inches(2*r), Inches(2*r))
                set_cell_or_shape_fill(oval, color, transparency=55)
                set_shape_line(oval, color, 0)

            add_textbox(slide, 0.75, 1.45, 7.3, 1.4, data["title"], size=34,
                        color="FFFFFF", bold=True)
            add_textbox(slide, 0.8, 3.05, 6.8, 0.8, data["subtitle"], size=20,
                        color="D9E2EC")
            add_textbox(slide, 0.8, 5.85, 4.0, 0.35, "دليل عملي باستخدام Python وpython-pptx", size=13,
                        color="56CCF2", bold=True)

            # بطاقة مصغرة تمثل الشرائح
            for i in range(3):
                card = rounded_card(slide, 8.3+i*0.45, 2.0+i*0.35, 3.2, 2.1, fill="FFFFFF", line="FFFFFF")
                add_textbox(slide, 8.6+i*0.45, 2.3+i*0.35, 2.5, 0.25, "شريحة آلية", size=12,
                            color=COLORS["navy"], bold=True)
                for j in range(3):
                    line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(8.6+i*0.45), Inches(2.75+i*0.35+j*0.22), Inches(1.9), Inches(0.08))
                    set_cell_or_shape_fill(line, [COLORS["blue"], COLORS["orange"], COLORS["cyan"]][j], transparency=10)
                    set_shape_line(line, "FFFFFF", 0)
            continue

        add_background(slide, COLORS["light"])
        add_title(slide, data["title"], data.get("summary"), index)
        add_footer(slide)

        # الشريحة الأولى منطقية/خط أنابيب
        if index == 2:
            add_pipeline(slide, ["تحليل", "مخطط", "تصميم", "مرئيات", "تركيب", "تصدير"], y=2.05)
            add_bullets(slide, 0.9, 4.65, 11.4, 1.5, data["bullets"], size=15)
            continue

        kind, visual_path = choose_visual(data)
        add_visual_panel(slide, visual_path, kind)

        # النص الأساسي في الجهة اليسرى بصريًا، مع محاذاة RTL داخل الصندوق
        add_bullets(slide, 0.75, 1.75, 6.75, 3.2, data.get("bullets", []), size=17)

        # كتل الكود في شرائح الكود
        if data.get("code"):
            add_code_block(slide, 0.8, 5.05, 7.0, 1.35, data["code"], "كود مبسط")
        else:
            # شريط مبدأ تنفيذي
            callout = rounded_card(slide, 0.8, 5.15, 6.9, 0.95, fill="FFFFFF", line=COLORS["blue"])
            add_textbox(slide, 1.0, 5.36, 6.5, 0.4,
                        "قاعدة عملية: افصل المحتوى عن التصميم، واجعل اختيار المرئيات قائمًا على البيانات.",
                        size=13, color=COLORS["navy"], bold=True)

    prs.save(output_path)
    return output_path


if __name__ == "__main__":
    result = build_deck(DECK_CONTENT, OUTPUT_PPTX)
    print(f"تم إنشاء العرض بنجاح: {result.resolve()}")
    print(f"عدد الشرائح: {len(DECK_CONTENT)}")
    print(f"المجلد المساعد: {ASSET_DIR.resolve()}")
