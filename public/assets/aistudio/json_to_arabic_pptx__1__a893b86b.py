# -*- coding: utf-8 -*-
"""تطبيق JSON → PowerPoint عربي باستخدام python-pptx.

التثبيت:
    pip install python-pptx

التشغيل:
    python json_to_arabic_pptx.py deck_structure.json output/deck.pptx
"""
from __future__ import annotations

import json
import sys
from pathlib import Path
from typing import Any, Dict, List

from pptx import Presentation
from pptx.enum.text import PP_ALIGN, MSO_AUTO_SIZE
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.oxml.xmlchemy import OxmlElement
from pptx.oxml.ns import qn


# -----------------------------------------------------------------------------
# إعدادات التصميم
# -----------------------------------------------------------------------------

COLORS = {
    "navy": "102A43",
    "blue": "2F80ED",
    "cyan": "56CCF2",
    "orange": "F2994A",
    "green": "27AE60",
    "white": "FFFFFF",
    "light": "F4F7FB",
    "dark": "243B53",
    "muted": "627D98",
    "border": "D9E2EC",
}

FONT_ARABIC = "Arial"
SLIDE_WIDTH = 13.333
SLIDE_HEIGHT = 7.5


def color(value: str) -> RGBColor:
    value = value.replace("#", "")
    return RGBColor(int(value[0:2], 16), int(value[2:4], 16), int(value[4:6], 16))


def set_rtl(paragraph):
    """إضافة RTL إلى فقرة PowerPoint عبر XML."""
    p_pr = paragraph._p.get_or_add_pPr()
    rtl = p_pr.find(qn("a:rtl"))
    if rtl is None:
        rtl = OxmlElement("a:rtl")
        p_pr.append(rtl)
    rtl.set("val", "1")


def set_complex_script_font(run, font_name: str):
    """تحديد خط النص العربي في خصائص Complex Script."""
    r_pr = run._r.get_or_add_rPr()
    cs = r_pr.find(qn("a:cs"))
    if cs is None:
        cs = OxmlElement("a:cs")
        r_pr.append(cs)
    cs.set("typeface", font_name)


def configure_run(run, size=18, font=FONT_ARABIC, color_name="dark", bold=False):
    run.font.name = font
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color(COLORS[color_name] if color_name in COLORS else color_name)
    set_complex_script_font(run, font)


def fill_shape(shape, fill_color: str, line_color: str | None = None):
    shape.fill.solid()
    shape.fill.fore_color.rgb = color(COLORS.get(fill_color, fill_color))
    shape.line.color.rgb = color(COLORS.get(line_color or fill_color, line_color or fill_color))


def add_text(slide, x, y, w, h, text, size=18, color_name="dark",
             bold=False, align=PP_ALIGN.RIGHT, rtl=True, font=FONT_ARABIC):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    frame = box.text_frame
    frame.clear()
    frame.word_wrap = True
    frame.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
    frame.margin_left = Inches(0.08)
    frame.margin_right = Inches(0.08)
    frame.margin_top = Inches(0.04)
    frame.margin_bottom = Inches(0.04)

    paragraph = frame.paragraphs[0]
    paragraph.alignment = align
    if rtl:
        set_rtl(paragraph)

    run = paragraph.add_run()
    run.text = str(text)
    configure_run(run, size, font, color_name, bold)
    return box


def add_rich_text(paragraph, value: Any, size=18, color_name="dark", bold=False):
    """إضافة نص عادي أو كائن نصي غني إلى فقرة."""
    if isinstance(value, dict):
        text = value.get("text", "")
        run = paragraph.add_run()
        run.text = str(text)
        configure_run(
            run,
            size=value.get("size", size),
            font=value.get("font", FONT_ARABIC),
            color_name=value.get("color", color_name),
            bold=value.get("bold", bold),
        )
    else:
        run = paragraph.add_run()
        run.text = str(value)
        configure_run(run, size, FONT_ARABIC, color_name, bold)


def add_bullets(slide, x, y, w, h, items: List[Any], size=18):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    frame = box.text_frame
    frame.clear()
    frame.word_wrap = True
    frame.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
    frame.margin_left = Inches(0.1)
    frame.margin_right = Inches(0.1)
    frame.margin_top = Inches(0.04)
    frame.margin_bottom = Inches(0.04)

    for index, item in enumerate(items):
        p = frame.paragraphs[0] if index == 0 else frame.add_paragraph()
        p.alignment = PP_ALIGN.RIGHT
        p.space_after = Pt(8)
        set_rtl(p)
        bullet = p.add_run()
        bullet.text = "• "
        configure_run(bullet, size, "Arial", "blue", True)
        add_rich_text(p, item, size=size)
    return box


def set_cell_text(cell, value, size=15, bold=False, color_name="dark"):
    cell.text = ""
    frame = cell.text_frame
    frame.clear()
    frame.word_wrap = True
    frame.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
    frame.margin_left = Inches(0.06)
    frame.margin_right = Inches(0.06)
    frame.margin_top = Inches(0.04)
    frame.margin_bottom = Inches(0.04)
    p = frame.paragraphs[0]
    p.alignment = PP_ALIGN.RIGHT
    set_rtl(p)
    run = p.add_run()
    run.text = str(value)
    configure_run(run, size=size, bold=bold, color_name=color_name)


def set_cell_fill(cell, hex_color: str):
    tc_pr = cell._tc.get_or_add_tcPr()
    solid_fill = tc_pr.find(qn("a:solidFill"))
    if solid_fill is None:
        solid_fill = OxmlElement("a:solidFill")
        tc_pr.append(solid_fill)
    srgb = solid_fill.find(qn("a:srgbClr"))
    if srgb is None:
        srgb = OxmlElement("a:srgbClr")
        solid_fill.append(srgb)
    srgb.set("val", hex_color.replace("#", ""))


def set_cell_border(cell, color_hex="D9E2EC", width="12700"):
    """إضافة حدود بسيطة للخلية عبر XML."""
    tc = cell._tc
    tc_pr = tc.get_or_add_tcPr()
    for edge in ("a:lnL", "a:lnR", "a:lnT", "a:lnB"):
        line = tc_pr.find(qn(edge))
        if line is None:
            line = OxmlElement(edge)
            tc_pr.append(line)
        line.set("w", width)
        solid = OxmlElement("a:solidFill")
        srgb = OxmlElement("a:srgbClr")
        srgb.set("val", color_hex.replace("#", ""))
        solid.append(srgb)
        line.append(solid)
        prst = OxmlElement("a:prstDash")
        prst.set("val", "solid")
        line.append(prst)


def add_table(slide, x, y, w, h, table_data: Dict[str, Any]):
    headers = table_data["headers"]
    rows = table_data["rows"]
    row_count = len(rows) + 1
    col_count = len(headers)

    shape = slide.shapes.add_table(row_count, col_count, Inches(x), Inches(y), Inches(w), Inches(h))
    table = shape.table
    col_width = Inches(w / col_count)
    for column in table.columns:
        column.width = col_width

    for col, header in enumerate(headers):
        cell = table.cell(0, col)
        set_cell_fill(cell, COLORS["navy"])
        set_cell_text(cell, header, size=15, bold=True, color_name="white")
        set_cell_border(cell, COLORS["navy"])

    for row_index, row in enumerate(rows, start=1):
        for col_index, value in enumerate(row):
            cell = table.cell(row_index, col_index)
            set_cell_fill(cell, COLORS["white"] if row_index % 2 else "EEF4FA")
            set_cell_text(cell, value, size=14)
            set_cell_border(cell, COLORS["border"])

    return table


def add_header(slide, title: str, subtitle: str | None, number: int):
    add_text(slide, 0.65, 0.35, 11.2, 0.55, title, size=27, bold=True, color_name="navy")
    if subtitle:
        add_text(slide, 0.68, 0.92, 11.0, 0.42, subtitle, size=13, color_name="muted")
    add_text(slide, 12.15, 0.4, 0.55, 0.3, number, size=12, bold=True, color_name="blue", align=PP_ALIGN.CENTER)


def apply_background(slide, background="light"):
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = color(COLORS[background])


def add_footer(slide, text="مولد من JSON باستخدام Python وpython-pptx"):
    add_text(slide, 0.6, 7.12, 6.5, 0.18, text, size=8, color_name="muted")


def add_cover(prs, slide, data):
    apply_background(slide, "navy")
    title = data.get("title", "عرض عربي آلي")
    subtitle = data.get("subtitle", "مولد من ملف JSON")
    add_text(slide, 0.8, 1.6, 7.0, 1.3, title, size=35, color_name="white", bold=True)
    add_text(slide, 0.85, 3.1, 6.5, 0.8, subtitle, size=20, color_name="cyan")

    # بطاقات زخرفية تمثل الشرائح
    for i, accent in enumerate(["blue", "orange", "cyan"]):
        card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,
                                      Inches(8.2 + i * 0.45), Inches(1.95 + i * 0.35),
                                      Inches(3.2), Inches(2.15))
        fill_shape(card, "white", "white")
        add_text(slide, 8.45 + i * 0.45, 2.28 + i * 0.35, 2.55, 0.25,
                 "شريحة عربية", size=12, color_name="navy", bold=True)
        for j in range(3):
            line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE,
                                          Inches(8.45 + i * 0.45), Inches(2.75 + i * 0.35 + j * 0.22),
                                          Inches(2.0), Inches(0.08))
            fill_shape(line, ["blue", "orange", "cyan"][j], ["blue", "orange", "cyan"][j])


def build_from_json(config: Dict[str, Any], output_path: Path):
    prs = Presentation()
    prs.slide_width = Inches(SLIDE_WIDTH)
    prs.slide_height = Inches(SLIDE_HEIGHT)
    blank = prs.slide_layouts[6]

    slides = config.get("slides", [])
    if not slides:
        raise ValueError("ملف JSON لا يحتوي على slides")

    for index, data in enumerate(slides, start=1):
        slide = prs.slides.add_slide(blank)
        if data.get("type") == "cover" or index == 1:
            add_cover(prs, slide, data)
            continue

        apply_background(slide, data.get("background", "light"))
        add_header(slide, data.get("title", f"شريحة {index}"), data.get("subtitle"), index)
        add_footer(slide, config.get("footer", "مولد من JSON باستخدام Python وpython-pptx"))

        layout = data.get("layout", "bullets")
        if layout == "table":
            table = data.get("table")
            if not table:
                raise ValueError(f"الشريحة {index} من نوع table تحتاج table")
            add_table(slide, 0.75, 1.65, 11.85, 4.7, table)

        elif layout == "two_column":
            add_bullets(slide, 0.75, 1.65, 5.75, 4.9, data.get("bullets", []), size=17)
            add_table(slide, 6.75, 1.75, 5.75, 3.8, data["table"])

        elif layout == "mixed":
            add_bullets(slide, 0.75, 1.55, 5.6, 2.0, data.get("bullets", []), size=16)
            if data.get("table"):
                add_table(slide, 0.75, 3.75, 11.85, 2.35, data["table"])

        else:
            add_bullets(slide, 0.9, 1.7, 11.5, 4.8, data.get("bullets", []), size=20)

    prs.save(output_path)
    return output_path


def main():
    if len(sys.argv) < 2:
        print("الاستخدام: python json_to_arabic_pptx.py deck_structure.json [output.pptx]")
        raise SystemExit(2)

    json_path = Path(sys.argv[1])
    output_path = Path(sys.argv[2]) if len(sys.argv) > 2 else Path("output/deck_from_json.pptx")
    output_path.parent.mkdir(parents=True, exist_ok=True)

    with json_path.open("r", encoding="utf-8") as file:
        config = json.load(file)

    result = build_from_json(config, output_path)
    print(f"تم إنشاء العرض: {result.resolve()}")
    print(f"عدد الشرائح: {len(config.get('slides', []))}")


if __name__ == "__main__":
    main()
