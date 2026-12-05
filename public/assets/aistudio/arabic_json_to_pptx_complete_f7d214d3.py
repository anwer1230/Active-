# -*- coding: utf-8 -*-
"""تطبيق كامل: JSON -> عرض PowerPoint عربي باستخدام python-pptx.

التثبيت:
    pip install python-pptx pillow

التشغيل:
    python arabic_json_to_pptx_complete.py deck.json output/deck.pptx

يدعم JSON:
- title / subtitle / footer
- bullets
- tables: headers + rows
- layout: bullets | table | two_column | mixed
- keywords لاختيار أيقونة أو صورة تلقائيًا
- visual: {"path": "assets/file.png", "position": "left|right|center"}

ضع الصور الاختيارية في مجلد assets بجانب السكربت:
    assets/chart.png
    assets/code.png
    assets/design.png
    assets/image.png
    assets/export.png
    assets/table.png
    assets/default.png
"""

from __future__ import annotations

import json
import re
import sys
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Tuple

from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches, Pt


# -----------------------------------------------------------------------------
# إعدادات التصميم
# -----------------------------------------------------------------------------

BASE_DIR = Path(__file__).resolve().parent
ASSET_DIR = BASE_DIR / "assets"
ASSET_DIR.mkdir(exist_ok=True)

COLORS = {
    "navy": "102A43",
    "blue": "2F80ED",
    "cyan": "56CCF2",
    "orange": "F2994A",
    "green": "27AE60",
    "red": "EB5757",
    "yellow": "F2C94C",
    "white": "FFFFFF",
    "light": "F4F7FB",
    "dark": "243B53",
    "muted": "627D98",
    "border": "D9E2EC",
}

FONT_ARABIC = "Arial"
FONT_CODE = "Consolas"
SLIDE_W = 13.333
SLIDE_H = 7.5

# قاموس اختيار المرئيات حسب الكلمات المفتاحية.
VISUAL_MAP = {
    "رسم": "chart.png",
    "مخطط": "chart.png",
    "بيانات": "chart.png",
    "تحليل": "chart.png",
    "كود": "code.png",
    "برمجة": "code.png",
    "برمجي": "code.png",
    "بايثون": "code.png",
    "python": "code.png",
    "json": "code.png",
    "تصميم": "design.png",
    "ألوان": "design.png",
    "الوان": "design.png",
    "تخطيط": "design.png",
    "خطوط": "design.png",
    "صورة": "image.png",
    "صور": "image.png",
    "مرئيات": "image.png",
    "أيقونات": "image.png",
    "ايقونات": "image.png",
    "تصدير": "export.png",
    "باوربوينت": "export.png",
    "powerpoint": "export.png",
    "pptx": "export.png",
    "جدول": "table.png",
    "جداول": "table.png",
}


# -----------------------------------------------------------------------------
# النص العربي وRTL
# -----------------------------------------------------------------------------


def rgb(value: str) -> RGBColor:
    value = value.replace("#", "")
    return RGBColor(int(value[0:2], 16), int(value[2:4], 16), int(value[4:6], 16))


def normalize_arabic(text: Any) -> str:
    """توحيد النص قبل البحث عن الكلمات المفتاحية."""
    text = str(text or "").lower().strip()
    text = re.sub(r"[\u064B-\u065F\u0670]", "", text)  # التشكيل
    text = text.replace("أ", "ا").replace("إ", "ا").replace("آ", "ا")
    text = text.replace("ى", "ي")
    text = re.sub(r"[^\w\s\u0600-\u06FF-]", " ", text)
    return re.sub(r"\s+", " ", text)


def set_rtl(paragraph) -> None:
    """إضافة خاصية RTL إلى XML الخاص بفقرة PowerPoint."""
    p_pr = paragraph._p.get_or_add_pPr()
    rtl = p_pr.find(qn("a:rtl"))
    if rtl is None:
        rtl = OxmlElement("a:rtl")
        p_pr.append(rtl)
    rtl.set("val", "1")


def set_complex_script_font(run, font_name: str = FONT_ARABIC) -> None:
    """تحديد خط Complex Script حتى يتعامل PowerPoint مع العربية بشكل صحيح."""
    r_pr = run._r.get_or_add_rPr()
    cs = r_pr.find(qn("a:cs"))
    if cs is None:
        cs = OxmlElement("a:cs")
        r_pr.append(cs)
    cs.set("typeface", font_name)


def style_run(run, size=18, color_name="dark", bold=False, font=FONT_ARABIC):
    run.font.name = font
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = rgb(COLORS.get(color_name, color_name))
    set_complex_script_font(run, font)


def configure_text_frame(frame):
    frame.clear()
    frame.word_wrap = True
    frame.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
    frame.margin_left = Inches(0.08)
    frame.margin_right = Inches(0.08)
    frame.margin_top = Inches(0.05)
    frame.margin_bottom = Inches(0.05)


def add_text(slide, x, y, w, h, text: Any, size=18, color_name="dark",
             bold=False, align=PP_ALIGN.RIGHT, rtl=True, font=FONT_ARABIC):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    frame = box.text_frame
    configure_text_frame(frame)
    p = frame.paragraphs[0]
    p.alignment = align
    if rtl:
        set_rtl(p)
    run = p.add_run()
    run.text = str(text)
    style_run(run, size, color_name, bold, font)
    return box


def add_bullet_text(paragraph, value: Any, size=18):
    """يدعم العنصر النصي أو كائنًا غنيًا مثل {text, bold, color}."""
    if isinstance(value, dict):
        text = value.get("text", "")
        run = paragraph.add_run()
        run.text = str(text)
        style_run(
            run,
            value.get("size", size),
            value.get("color", "dark"),
            value.get("bold", False),
            value.get("font", FONT_ARABIC),
        )
    else:
        run = paragraph.add_run()
        run.text = str(value)
        style_run(run, size, "dark", False, FONT_ARABIC)


def add_bullets(slide, x, y, w, h, items: Iterable[Any], size=18):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    frame = box.text_frame
    configure_text_frame(frame)
    for index, item in enumerate(items):
        p = frame.paragraphs[0] if index == 0 else frame.add_paragraph()
        p.alignment = PP_ALIGN.RIGHT
        p.space_after = Pt(8)
        set_rtl(p)
        bullet = p.add_run()
        bullet.text = "• "
        style_run(bullet, size, "blue", True)
        add_bullet_text(p, item, size)
    return box


# -----------------------------------------------------------------------------
# الصور والأيقونات التلقائية
# -----------------------------------------------------------------------------


def create_default_visual() -> Path:
    path = ASSET_DIR / "default.png"
    if path.exists():
        return path
    image = Image.new("RGB", (900, 600), "#102A43")
    draw = ImageDraw.Draw(image)
    draw.rounded_rectangle((45, 45, 855, 555), radius=35, outline="#56CCF2", width=8)
    draw.ellipse((330, 150, 570, 390), fill="#2F80ED", outline="#F2994A", width=12)
    draw.text((416, 255), "AUTO", fill="white")
    image.save(path)
    return path


def collect_slide_text(data: Dict[str, Any]) -> str:
    parts = [data.get("title", ""), data.get("subtitle", ""), data.get("summary", "")]
    parts.extend(data.get("keywords", []))
    for bullet in data.get("bullets", []):
        parts.append(bullet.get("text", "") if isinstance(bullet, dict) else bullet)
    table = data.get("table") or {}
    parts.extend(table.get("headers", []))
    for row in table.get("rows", []):
        parts.extend(row)
    return normalize_arabic(" ".join(map(str, parts)))


def choose_visual(data: Dict[str, Any]) -> Tuple[Path, str]:
    """يعطي أولوية لصورة JSON المباشرة، ثم للكلمات المفتاحية، ثم للصورة الافتراضية."""
    direct = data.get("visual")
    if isinstance(direct, dict) and direct.get("path"):
        path = Path(direct["path"])
        if not path.is_absolute():
            path = BASE_DIR / path
        if path.exists():
            return path, direct.get("position", "right")
        print(f"تحذير: الصورة المحددة غير موجودة: {path}")

    text = collect_slide_text(data)
    matches: List[Tuple[int, Path]] = []
    for keyword, filename in VISUAL_MAP.items():
        if normalize_arabic(keyword) in text:
            path = ASSET_DIR / filename
            if path.exists():
                matches.append((len(normalize_arabic(keyword)), path))
    if matches:
        matches.sort(key=lambda item: item[0], reverse=True)
        position = data.get("visual", {}).get("position", "right") if isinstance(data.get("visual"), dict) else "right"
        return matches[0][1], position

    return create_default_visual(), "right"


def add_visual(slide, image_path: Path, position="right", width=3.85, height=3.85):
    if position == "left":
        x, y = 0.7, 1.65
    elif position == "center":
        x, y = (SLIDE_W - width) / 2, 1.75
    else:
        x, y = 8.75, 1.65

    card = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE,
        Inches(x - 0.12), Inches(y - 0.12),
        Inches(width + 0.24), Inches(height + 0.24),
    )
    card.fill.solid()
    card.fill.fore_color.rgb = rgb(COLORS["white"])
    card.line.color.rgb = rgb(COLORS["border"])
    return slide.shapes.add_picture(str(image_path), Inches(x), Inches(y), Inches(width), Inches(height))


# -----------------------------------------------------------------------------
# الجداول والتصميم
# -----------------------------------------------------------------------------


def fill_shape(shape, fill_name: str, line_name: Optional[str] = None):
    shape.fill.solid()
    shape.fill.fore_color.rgb = rgb(COLORS.get(fill_name, fill_name))
    shape.line.color.rgb = rgb(COLORS.get(line_name or fill_name, line_name or fill_name))


def add_header(slide, title: str, subtitle: Optional[str], number: int):
    add_text(slide, 0.65, 0.32, 11.1, 0.58, title, size=27, color_name="navy", bold=True)
    if subtitle:
        add_text(slide, 0.68, 0.92, 11.0, 0.4, subtitle, size=13, color_name="muted")
    add_text(slide, 12.15, 0.4, 0.55, 0.3, number, size=12, color_name="blue", bold=True, align=PP_ALIGN.CENTER)


def add_footer(slide, text: str):
    add_text(slide, 0.6, 7.12, 7.5, 0.18, text, size=8, color_name="muted")


def set_cell_text(cell, value: Any, size=14, bold=False, color_name="dark"):
    frame = cell.text_frame
    configure_text_frame(frame)
    p = frame.paragraphs[0]
    p.alignment = PP_ALIGN.RIGHT
    set_rtl(p)
    run = p.add_run()
    run.text = str(value)
    style_run(run, size, color_name, bold)


def set_cell_fill(cell, value: str):
    tc_pr = cell._tc.get_or_add_tcPr()
    solid = tc_pr.find(qn("a:solidFill"))
    if solid is None:
        solid = OxmlElement("a:solidFill")
        tc_pr.append(solid)
    srgb = solid.find(qn("a:srgbClr"))
    if srgb is None:
        srgb = OxmlElement("a:srgbClr")
        solid.append(srgb)
    srgb.set("val", COLORS.get(value, value).replace("#", ""))


def set_cell_border(cell, value="border"):
    tc_pr = cell._tc.get_or_add_tcPr()
    for edge_name in ("a:lnL", "a:lnR", "a:lnT", "a:lnB"):
        edge = tc_pr.find(qn(edge_name))
        if edge is None:
            edge = OxmlElement(edge_name)
            tc_pr.append(edge)
        edge.set("w", "12700")
        solid = OxmlElement("a:solidFill")
        srgb = OxmlElement("a:srgbClr")
        srgb.set("val", COLORS[value].replace("#", ""))
        solid.append(srgb)
        edge.append(solid)
        dash = OxmlElement("a:prstDash")
        dash.set("val", "solid")
        edge.append(dash)


def add_table(slide, table_data: Dict[str, Any], x=0.75, y=1.65, w=11.85, h=4.65):
    headers = table_data.get("headers", [])
    rows = table_data.get("rows", [])
    if not headers:
        raise ValueError("table.headers لا يمكن أن تكون فارغة")

    rows_count = len(rows) + 1
    cols_count = len(headers)
    shape = slide.shapes.add_table(rows_count, cols_count, Inches(x), Inches(y), Inches(w), Inches(h))
    table = shape.table
    for column in table.columns:
        column.width = Inches(w / cols_count)

    for col, header in enumerate(headers):
        cell = table.cell(0, col)
        set_cell_fill(cell, "navy")
        set_cell_text(cell, header, size=15, bold=True, color_name="white")
        set_cell_border(cell)

    for row_index, row in enumerate(rows, start=1):
        for col_index in range(cols_count):
            value = row[col_index] if col_index < len(row) else ""
            cell = table.cell(row_index, col_index)
            set_cell_fill(cell, "white" if row_index % 2 else "light")
            set_cell_text(cell, value, size=14)
            set_cell_border(cell)
    return table


# -----------------------------------------------------------------------------
# إنشاء الشرائح
# -----------------------------------------------------------------------------


def set_background(slide, color_name="light"):
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = rgb(COLORS[color_name])


def add_cover(slide, data: Dict[str, Any]):
    set_background(slide, "navy")
    add_text(slide, 0.8, 1.55, 7.1, 1.4, data.get("title", "عرض عربي آلي"), size=35, color_name="white", bold=True)
    add_text(slide, 0.85, 3.1, 6.6, 0.8, data.get("subtitle", "مولد من JSON"), size=20, color_name="cyan")
    for i, accent in enumerate(("blue", "orange", "cyan")):
        card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(8.25 + i * 0.45), Inches(1.95 + i * 0.35), Inches(3.1), Inches(2.15))
        fill_shape(card, "white", "white")
        add_text(slide, 8.5 + i * 0.45, 2.3 + i * 0.35, 2.45, 0.25, "شريحة عربية", size=12, color_name="navy", bold=True)
        for j, line_color in enumerate(("blue", "orange", "cyan")):
            line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(8.5 + i * 0.45), Inches(2.75 + i * 0.35 + j * 0.22), Inches(1.95), Inches(0.08))
            fill_shape(line, line_color, line_color)


def build_deck(config: Dict[str, Any], output_path: Path):
    slides_data = config.get("slides")
    if not isinstance(slides_data, list) or not slides_data:
        raise ValueError("يجب أن يحتوي JSON على مصفوفة slides غير فارغة")

    prs = Presentation()
    prs.slide_width = Inches(SLIDE_W)
    prs.slide_height = Inches(SLIDE_H)
    blank = prs.slide_layouts[6]

    for index, data in enumerate(slides_data, start=1):
        slide = prs.slides.add_slide(blank)
        if index == 1 or data.get("type") == "cover":
            add_cover(slide, data)
            continue

        set_background(slide, data.get("background", "light"))
        add_header(slide, data.get("title", f"شريحة {index}"), data.get("subtitle"), index)
        add_footer(slide, config.get("footer", "مولد من JSON باستخدام Python وpython-pptx"))

        layout = data.get("layout", "bullets")
        visual_path, position = choose_visual(data)

        # الجدول الكامل لا يحتاج إلى مرئي جانبي حتى لا يضيق النص.
        if layout == "table":
            add_table(slide, data["table"])
            continue

        if layout == "two_column":
            add_visual(slide, visual_path, position="left", width=3.7, height=3.7)
            add_bullets(slide, 4.8, 1.65, 3.5, 3.9, data.get("bullets", []), size=16)
            if data.get("table"):
                add_table(slide, data["table"], x=8.55, y=1.7, w=4.0, h=3.7)
            continue

        if layout == "mixed":
            add_bullets(slide, 0.75, 1.45, 11.8, 1.7, data.get("bullets", []), size=15)
            if data.get("table"):
                add_table(slide, data["table"], x=0.75, y=3.25, w=11.85, h=2.75)
            continue

        # التخطيط الافتراضي: نص + مرئي آلي.
        if position == "left":
            add_visual(slide, visual_path, position="left")
            text_x = 4.9
        else:
            add_visual(slide, visual_path, position="right")
            text_x = 0.75
        add_bullets(slide, text_x, 1.65, 7.35, 4.7, data.get("bullets", []), size=17)

    prs.save(output_path)
    return output_path


def main():
    if len(sys.argv) < 2:
        print("الاستخدام: python arabic_json_to_pptx_complete.py deck.json [output.pptx]")
        raise SystemExit(2)

    json_path = Path(sys.argv[1]).expanduser().resolve()
    output_path = Path(sys.argv[2] if len(sys.argv) > 2 else "output/arabic_deck.pptx").expanduser().resolve()
    output_path.parent.mkdir(parents=True, exist_ok=True)

    with json_path.open("r", encoding="utf-8") as file:
        config = json.load(file)

    result = build_deck(config, output_path)
    print(f"تم إنشاء العرض بنجاح: {result}")
    print(f"عدد الشرائح: {len(config['slides'])}")
    print(f"مجلد الأصول: {ASSET_DIR}")


if __name__ == "__main__":
    main()
