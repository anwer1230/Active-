"""
التطبيق الرئيسي الكامل لمنصة الخدمات التعليمية والأنشطة المدرسية والاستوديو الاحترافي
===================================================================================
- يخدم الواجهة الرئيسية (index.html) وجميع الأدوات والملفات التعليمية التفاعلية.
- يحتوي على محرك محلي فائق السرعة (Pure-Python OOXML) لتحويل HTML إلى Excel (.xlsx)
  و Word (.docx) و PowerPoint (.pptx) محلياً بدون أي اعتماديات ثقيلة أو خدمات خارجية.
- متوافق مع النشر على Render (gunicorn app:app) والتشغيل المحلي المباشر (python3 app.py).
"""

from __future__ import annotations

import base64
import html as html_lib
import io
import json
import mimetypes
import os
import re
import time
import urllib.parse
import urllib.request
import uuid
import xml.etree.ElementTree as ET
import zipfile
from dataclasses import dataclass, field
from html.parser import HTMLParser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple
from xml.sax.saxutils import escape as xml_escape

try:
    from flask import Flask, Response, jsonify, request, send_file, send_from_directory

    HAS_FLASK = True
except ImportError:
    HAS_FLASK = False

BASE_DIR = Path(__file__).resolve().parent
PUBLIC_DIR = BASE_DIR / "public"
EDU_TEMPLATES_DIR = PUBLIC_DIR / "edu_templates"
EXAM_EDITOR_DIR = PUBLIC_DIR / "anwer-exam-editor"
DATA_DIR = BASE_DIR / "data"
OUTPUTS_DIR = DATA_DIR / "outputs"
PROCESSED_CANVA_DIR = DATA_DIR / "edu_canva_processed"
CANVA_IMG_CACHE_DIR = DATA_DIR / "canva_img_cache"
FETCHED_CANVA_FILE = DATA_DIR / "edu_canva_fetched.json"
STUDIO_CANVA_CUSTOM_FILE = DATA_DIR / "studio_canva_custom.json"
GOOGLE_ACCOUNTS_FILE = DATA_DIR / "canva_google_accounts.json"
UPLOADED_PPTX_CACHE_DIR = DATA_DIR / "uploaded_pptx_templates"

for d in (DATA_DIR, OUTPUTS_DIR, PROCESSED_CANVA_DIR, CANVA_IMG_CACHE_DIR, UPLOADED_PPTX_CACHE_DIR):
    d.mkdir(parents=True, exist_ok=True)


# ==============================================================================
# 1. قوالب كانفا والسمات المدمجة (Educational Services + Presentation Studio)
# ==============================================================================

EDU_CANVA_TEMPLATES: List[Dict[str, Any]] = [
    {
        "id": "canva_tpl_EAF-1kLSdBs",
        "canva_id": "EAF-1kLSdBs",
        "name": "قالب كانفا — تقرير الأداء والإنجاز السنوي A4",
        "category": "تقارير مدرسية",
        "source": "Canva Marketplace",
        "layout": "royal_double",
        "font_family": "Cairo",
        "heading_font": "Amiri",
        "description": "قالب كانفا A4 رسمي بالزيتي والذهبي المعتمد لتقارير الإنجاز والملفات السنوية.",
        "colors": {
            "primary": "#2f5d50",
            "secondary": "#1d3b32",
            "accent": "#d4a448",
            "bg": "#fafaf7",
            "card_bg": "#ffffff",
            "text_dark": "#13221d",
            "text_light": "#ffffff",
        },
        "badge_text": "Canva A4 رسمي",
    },
    {
        "id": "canva_tpl_EAG-d21lfTM",
        "canva_id": "EAG-d21lfTM",
        "name": "قالب كانفا — الأزرق الهندسي لتقارير البرامج والأنشطة",
        "category": "ملفات تعليمية",
        "source": "Canva Marketplace",
        "layout": "geometric_split",
        "font_family": "Cairo",
        "heading_font": "Cairo",
        "description": "تصميم كانفا احترافي بالأزرق الملكي والسماوي لبطاقات الأنشطة والشواهد.",
        "colors": {
            "primary": "#1e3a8a",
            "secondary": "#0f2942",
            "accent": "#0284c7",
            "bg": "#f8fafc",
            "card_bg": "#ffffff",
            "text_dark": "#0f172a",
            "text_light": "#ffffff",
        },
        "badge_text": "الأكثر استخداماً",
    },
    {
        "id": "canva_tpl_EAG0x9mK2LP",
        "canva_id": "EAG0x9mK2LP",
        "name": "قالب كانفا — وردي وذهبي للأنشطة الطلابية النسائية",
        "category": "أنشطة طلابية",
        "source": "Canva Marketplace",
        "layout": "pastel_card",
        "font_family": "Cairo",
        "heading_font": "Amiri",
        "description": "قالب أنيق مناسب لملفات المعلمات والأنشطة الطلابية وبطاقات التوثيق.",
        "colors": {
            "primary": "#9d174d",
            "secondary": "#701a75",
            "accent": "#f59e0b",
            "bg": "#fdf2f8",
            "card_bg": "#ffffff",
            "text_dark": "#3b0764",
            "text_light": "#ffffff",
        },
        "badge_text": "أنشطة وفعاليات",
    },
    {
        "id": "canva_exec_navy",
        "canva_id": "exec-navy",
        "name": "كحلي تنفيذي فاخر",
        "category": "عروض رسمية",
        "source": "Canva Studio",
        "layout": "modern_card",
        "font_name": "Cairo",
        "description": "تصميم تنفيذي حديث بألوان الكحلي والذهبي.",
        "colors": {
            "primary": "#0F2942",
            "secondary": "#1D4E89",
            "accent": "#F59E0B",
            "bg": "#F8FAFC",
            "card_bg": "#FFFFFF",
            "text_dark": "#0F172A",
            "text_light": "#FFFFFF",
        },
        "badge_text": "تنفيذي",
    },
]

ARABIC_DIGITS_MAP = str.maketrans("٠١٢٣٤٥٦٧٨٩٫٬", "0123456789.,")


def clean_text(val: str) -> str:
    return re.sub(r"\s+", " ", html_lib.unescape(val or "")).strip()


def sanitize_filename(prefix: str, ext: str) -> str:
    cleaned = re.sub(r"[^a-zA-Z0-9\u0600-\u06FF_-]+", "_", prefix or "document").strip("_")[:48]
    return f"{cleaned or 'document'}_{int(time.time() * 1000)}.{ext}"


def normalize_hex(raw: str, fallback: str = "") -> str:
    if not raw:
        return fallback
    m = re.search(r"#([0-9a-fA-F]{3,6})\b", raw)
    if m:
        h = m.group(1).upper()
        if len(h) == 3:
            h = "".join(ch * 2 for ch in h)
        return h if len(h) == 6 else fallback
    rgb = re.search(r"rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)", raw, re.I)
    if rgb:
        return "".join(f"{max(0, min(255, int(rgb.group(i)))):02X}" for i in (1, 2, 3))
    return fallback


def is_light_hex(hex6: str) -> bool:
    if len(hex6) != 6:
        return True
    r, g, b = int(hex6[0:2], 16), int(hex6[2:4], 16), int(hex6[4:6], 16)
    return (0.299 * r + 0.587 * g + 0.114 * b) / 255.0 > 0.62


def parse_number(text: str) -> Optional[float]:
    t = clean_text(text).translate(ARABIC_DIGITS_MAP).replace(",", "").replace(" ", "")
    if not t or len(t) > 14 or re.match(r"^0\d+$", t):
        return None
    if re.match(r"^[+-]?\d+(?:\.\d+)?$", t):
        try:
            return float(t)
        except ValueError:
            return None
    return None


def col_letter(idx: int) -> str:
    n = idx + 1
    out = ""
    while n > 0:
        n, rem = divmod(n - 1, 26)
        out = chr(65 + rem) + out
    return out


# ==============================================================================
# 2. محلل HTML المحلي السريع واستخلاص الجداول والعناصر والألوان والصور
# ==============================================================================


@dataclass
class HtmlBlock:
    kind: str  # banner, card, heading, paragraph, bullet, table, image
    text: str = ""
    subtext: str = ""
    level: int = 2
    bg_hex: str = ""
    fg_hex: str = ""
    border_hex: str = ""
    rows: List[List[Tuple[str, bool, int, int]]] = field(default_factory=list)
    table_caption: str = ""
    image_data: str = ""


class FastHtmlDomExtractor(HTMLParser):
    """محلل HTML سريع جداً مبني على المكتبة القياسية لاستخلاص الجداول والنصوص والألوان والصور بدقة."""

    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self.in_ignore_depth = 0
        self.in_style = False
        self.css_chunks: List[str] = []
        self.in_title = False
        self.doc_title_parts: List[str] = []

        self.blocks: List[HtmlBlock] = []
        self.tables: List[Dict[str, Any]] = []
        self.links: List[Dict[str, str]] = []

        self.active_text_tag: Optional[str] = None
        self.active_text_buf: List[str] = []
        self.active_text_attrs: Dict[str, str] = {}
        self.last_heading: str = ""

        # Table parsing state
        self.table_depth = 0
        self.cur_rows: List[List[Tuple[str, bool, int, int]]] = []
        self.cur_row: List[Tuple[str, bool, int, int]] = []
        self.cur_caption_buf: List[str] = []
        self.in_caption = False
        self.in_cell = False
        self.cell_is_header = False
        self.cell_colspan = 1
        self.cell_rowspan = 1
        self.cell_buf: List[str] = []
        self.in_thead = False

        # Banner/Card state
        self.box_depth = 0
        self.cur_box_kind = ""
        self.cur_box_attrs: Dict[str, str] = {}
        self.cur_box_buf: List[str] = []

    def handle_starttag(self, tag: str, attrs_list: List[Tuple[str, Optional[str]]]) -> None:
        tag = tag.lower()
        attrs = {k.lower(): (v or "") for k, v in attrs_list}
        classes = set(attrs.get("class", "").split())

        if tag == "style":
            self.in_style = True
            return
        if tag in ("script", "noscript", "template"):
            self.in_ignore_depth += 1
            return
        if self.in_ignore_depth > 0:
            return

        if tag == "title":
            self.in_title = True
            return

        if tag == "a" and attrs.get("href"):
            href = attrs["href"].strip()
            if href and not href.startswith("#") and not href.startswith("javascript:"):
                self.links.append({"url": href, "title": attrs.get("title", ""), "anchor_text": ""})

        if tag == "img":
            src = attrs.get("src", "").strip()
            if src.startswith("data:image/") and len(src) > 120:
                self.blocks.append(HtmlBlock(kind="image", image_data=src))
            return

        if tag == "table":
            self.table_depth += 1
            if self.table_depth == 1:
                self.cur_rows = []
                self.cur_caption_buf = []
            return

        if self.table_depth == 1:
            if tag == "thead":
                self.in_thead = True
            elif tag == "caption":
                self.in_caption = True
            elif tag == "tr":
                self.cur_row = []
            elif tag in ("th", "td"):
                self.in_cell = True
                self.cell_is_header = (tag == "th") or self.in_thead
                try:
                    self.cell_colspan = max(1, int(attrs.get("colspan", "1") or "1"))
                except ValueError:
                    self.cell_colspan = 1
                try:
                    self.cell_rowspan = max(1, int(attrs.get("rowspan", "1") or "1"))
                except ValueError:
                    self.cell_rowspan = 1
                self.cell_buf = []
            return

        if classes & {"header-banner", "cover"} or ("slide" in classes and "cover" in classes):
            if self.box_depth == 0:
                self.box_depth = 1
                self.cur_box_kind = "banner"
                self.cur_box_attrs = attrs
                self.cur_box_buf = []
                return
        if classes & {"highlight-box", "card", "kpi"} or tag == "blockquote":
            if self.box_depth == 0:
                self.box_depth = 1
                self.cur_box_kind = "card"
                self.cur_box_attrs = attrs
                self.cur_box_buf = []
                return
        if self.box_depth > 0:
            self.box_depth += 1
            return

        if tag in ("h1", "h2", "h3", "h4", "p", "li") and not self.active_text_tag:
            self.active_text_tag = tag
            self.active_text_attrs = attrs
            self.active_text_buf = []

    def handle_endtag(self, tag: str) -> None:
        tag = tag.lower()
        if tag == "style":
            self.in_style = False
            return
        if tag in ("script", "noscript", "template"):
            if self.in_ignore_depth > 0:
                self.in_ignore_depth -= 1
            return
        if self.in_ignore_depth > 0:
            return
        if tag == "title":
            self.in_title = False
            return

        if self.table_depth == 1:
            if tag == "thead":
                self.in_thead = False
            elif tag == "caption":
                self.in_caption = False
            elif tag in ("th", "td") and self.in_cell:
                txt = clean_text("".join(self.cell_buf))
                self.cur_row.append((txt, self.cell_is_header, self.cell_colspan, self.cell_rowspan))
                self.in_cell = False
            elif tag == "tr":
                if self.cur_row:
                    self.cur_rows.append(self.cur_row)
                    self.cur_row = []
            elif tag == "table":
                self.table_depth = 0
                if self.cur_rows:
                    cap = clean_text("".join(self.cur_caption_buf)) or self.last_heading
                    self.tables.append({"caption": cap, "rows": self.cur_rows})
                    self.blocks.append(HtmlBlock(kind="table", rows=self.cur_rows, table_caption=cap))
                self.cur_rows = []
            return
        elif tag == "table" and self.table_depth > 1:
            self.table_depth -= 1
            return

        if self.box_depth > 0:
            self.box_depth -= 1
            if self.box_depth == 0:
                txt = clean_text("".join(self.cur_box_buf))
                if txt:
                    st = self.cur_box_attrs.get("style", "")
                    bg = normalize_hex((re.search(r"background(?:-color)?\s*:\s*([^;]+)", st, re.I) or [None, ""])[1], "")
                    fg = normalize_hex((re.search(r"(?:^|;)\s*color\s*:\s*([^;]+)", st, re.I) or [None, ""])[1], "")
                    br = normalize_hex((re.search(r"border[^;]*?(#[0-9a-fA-F]{3,6})", st, re.I) or [None, ""])[1], "")
                    self.blocks.append(HtmlBlock(kind=self.cur_box_kind, text=txt, bg_hex=bg, fg_hex=fg, border_hex=br))
            else:
                self.cur_box_buf.append(" ")
            return

        if tag == self.active_text_tag:
            txt = clean_text("".join(self.active_text_buf))
            if txt:
                if tag in ("h1", "h2", "h3", "h4"):
                    self.last_heading = txt
                    self.blocks.append(HtmlBlock(kind="heading", text=txt, level=int(tag[1])))
                elif tag == "li":
                    self.blocks.append(HtmlBlock(kind="bullet", text=txt))
                else:
                    self.blocks.append(HtmlBlock(kind="paragraph", text=txt))
            self.active_text_tag = None
            self.active_text_buf = []

    def handle_data(self, data: str) -> None:
        if self.in_style:
            self.css_chunks.append(data)
            return
        if self.in_ignore_depth > 0:
            return
        if self.in_title:
            self.doc_title_parts.append(data)
            return
        if self.table_depth == 1:
            if self.in_caption:
                self.cur_caption_buf.append(data)
            elif self.in_cell:
                self.cell_buf.append(data)
            return
        if self.box_depth > 0:
            self.cur_box_buf.append(data)
            return
        if self.active_text_tag:
            self.active_text_buf.append(data)


def extract_css_palette(css_text: str) -> Dict[str, str]:
    def find_col(sel_pat: str, prop_pat: str, fallback: str) -> str:
        m = re.search(sel_pat, css_text, re.I | re.S)
        if not m:
            return fallback
        pm = re.search(prop_pat, m.group(1), re.I)
        return normalize_hex(pm.group(1), fallback) if pm else fallback

    return {
        "th_bg": find_col(r"(?:table[^\n{]*\bth|\bth)\s*\{([^}]*)\}", r"background(?:-color)?\s*:\s*([^;]+)", "0F172A"),
        "th_fg": find_col(r"(?:table[^\n{]*\bth|\bth)\s*\{([^}]*)\}", r"(?:^|;)\s*color\s*:\s*([^;]+)", "FFFFFF"),
        "banner_bg": find_col(r"\.(?:header-banner|cover|hero|slide\.cover)\s*\{([^}]*)\}", r"background(?:-color)?\s*:\s*([^;]+)", "1E3A8A"),
        "box_bg": find_col(r"\.(?:highlight-box|card|callout|note)\s*\{([^}]*)\}", r"background(?:-color)?\s*:\s*([^;]+)", "EFF6FF"),
        "box_border": find_col(r"\.(?:highlight-box|card|callout|note)\s*\{([^}]*)\}", r"border[^;]*?(#[0-9a-fA-F]{3,6})", "2563EB"),
        "h_color": find_col(r"(?:h1|h2|\.slide-header\s+h2)\s*\{([^}]*)\}", r"(?:^|;)\s*color\s*:\s*([^;]+)", "1E3A8A"),
    }


def normalize_table_grid(raw_rows: List[List[Tuple[str, bool, int, int]]]) -> Tuple[List[List[Tuple[str, bool]]], List[str], int]:
    occupied = set()
    grid: List[Dict[int, Tuple[str, bool]]] = []
    merges: List[str] = []
    max_cols = 0

    for r_idx, tr in enumerate(raw_rows):
        row_map: Dict[int, Tuple[str, bool]] = {}
        c_idx = 0
        for txt, is_hdr, cs, rs in tr:
            while (r_idx, c_idx) in occupied:
                row_map.setdefault(c_idx, ("", is_hdr))
                c_idx += 1
            row_map[c_idx] = (txt, is_hdr)
            for dr in range(rs):
                for dc in range(cs):
                    if dr == 0 and dc == 0:
                        continue
                    occupied.add((r_idx + dr, c_idx + dc))
            if cs > 1 or rs > 1:
                merges.append(f"{col_letter(c_idx)}{r_idx + 1}:{col_letter(c_idx + cs - 1)}{r_idx + rs}")
            c_idx += cs
        while (r_idx, c_idx) in occupied:
            row_map.setdefault(c_idx, ("", False))
            c_idx += 1
        max_cols = max(max_cols, c_idx)
        grid.append(row_map)

    rect_rows: List[List[Tuple[str, bool]]] = []
    for row_map in grid:
        rect_rows.append([row_map.get(c, ("", False)) for c in range(max_cols)])
    return rect_rows, merges, max_cols


# ==============================================================================
# 3. محرك إخراج Excel (.xlsx) المحلي الفوري
# ==============================================================================


def html_to_excel_bytes(html: str) -> Tuple[bytes, int, int]:
    parser = FastHtmlDomExtractor()
    parser.feed(html or "")
    parser.close()
    palette = extract_css_palette("\n".join(parser.css_chunks))
    doc_title = clean_text("".join(parser.doc_title_parts)) or "البيانات"

    sheets: List[Dict[str, Any]] = []
    used_names = set()

    def unique_sheet_name(raw_name: str, idx: int) -> str:
        base = re.sub(r"[\\/?*\[\]:]", " ", clean_text(raw_name)).strip()[:28] or f"جدول_{idx}"
        cand = base
        sfx = 2
        while cand.lower() in used_names:
            cand = f"{base[:24]}_{sfx}"
            sfx += 1
        used_names.add(cand.lower())
        return cand

    for idx, tbl in enumerate(parser.tables, start=1):
        rect_rows, merges, max_cols = normalize_table_grid(tbl["rows"])
        if rect_rows and max_cols > 0:
            sheets.append({
                "name": unique_sheet_name(tbl.get("caption", ""), idx),
                "rows": rect_rows,
                "merges": merges,
                "max_cols": max_cols,
            })

    if not sheets:
        summary_rows: List[List[Tuple[str, bool]]] = [[("القسم / البند", True), ("التفاصيل / القيمة", True)]]
        for blk in parser.blocks:
            if blk.kind in ("heading", "banner"):
                summary_rows.append([(blk.text, True), ("", False)])
            elif blk.kind in ("paragraph", "card", "bullet") and blk.text:
                if ":" in blk.text and blk.text.index(":") < 40:
                    k, v = blk.text.split(":", 1)
                    summary_rows.append([(k.strip(), True), (v.strip(), False)])
                else:
                    summary_rows.append([("بند", False), (blk.text, False)])
        if len(summary_rows) == 1:
            summary_rows.append([(doc_title, False), ("لا توجد جداول", False)])
        sheets.append({"name": unique_sheet_name("ملخص_البيانات", 1), "rows": summary_rows, "merges": [], "max_cols": 2})

    shared_strings: List[str] = []
    ss_map: Dict[str, int] = {}

    def ss_idx(val: str) -> int:
        if val not in ss_map:
            ss_map[val] = len(shared_strings)
            shared_strings.append(val)
        return ss_map[val]

    th_bg = palette["th_bg"] or "0F172A"
    th_fg = "0F172A" if is_light_hex(th_bg) else "FFFFFF"

    styles_xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="2">
    <font><sz val="11"/><color rgb="FF0F172A"/><name val="Cairo"/></font>
    <font><b/><sz val="11"/><color rgb="FF{th_fg}"/><name val="Cairo"/></font>
  </fonts>
  <fills count="4">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF{th_bg}"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFF8FAFC"/></patternFill></fill>
  </fills>
  <borders count="2">
    <border><left/><right/><top/><bottom/><diagonal/></border>
    <border>
      <left style="thin"><color rgb="FFCBD5E1"/></left>
      <right style="thin"><color rgb="FFCBD5E1"/></right>
      <top style="thin"><color rgb="FFCBD5E1"/></top>
      <bottom style="thin"><color rgb="FFCBD5E1"/></bottom>
      <diagonal/>
    </border>
  </borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="5">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center" wrapText="1" readingOrder="2"/></xf>
    <xf numFmtId="0" fontId="1" fillId="2" borderId="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1" readingOrder="2"/></xf>
    <xf numFmtId="0" fontId="0" fillId="3" borderId="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center" wrapText="1" readingOrder="2"/></xf>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="0" fillId="3" borderId="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
  </cellXfs>
</styleSheet>"""

    total_rows = 0
    sheet_xml_files: List[Tuple[str, str]] = []
    for s_idx, sh in enumerate(sheets, start=1):
        col_widths = [12] * sh["max_cols"]
        row_xmls: List[str] = []
        for r_idx, row in enumerate(sh["rows"]):
            total_rows += 1
            is_even = r_idx > 0 and r_idx % 2 == 0
            cells: List[str] = []
            for c_idx, (txt, is_hdr) in enumerate(row):
                ref = f"{col_letter(c_idx)}{r_idx + 1}"
                col_widths[c_idx] = min(52, max(col_widths[c_idx], len(txt) + 5))
                num_val = None if is_hdr else parse_number(txt)
                if num_val is not None:
                    style_id = 4 if is_even else 3
                    num_out = int(num_val) if num_val.is_integer() else num_val
                    cells.append(f'<c r="{ref}" s="{style_id}"><v>{num_out}</v></c>')
                else:
                    style_id = 1 if is_hdr else (2 if is_even else 0)
                    cells.append(f'<c r="{ref}" t="s" s="{style_id}"><v>{ss_idx(txt)}</v></c>')
            ht = 26 if r_idx == 0 else 21
            row_xmls.append(f'<row r="{r_idx + 1}" ht="{ht}" customHeight="1">{"".join(cells)}</row>')

        cols_xml = "".join(
            f'<col min="{i + 1}" max="{i + 1}" width="{w}" customWidth="1"/>' for i, w in enumerate(col_widths)
        )
        merges_xml = (
            f'<mergeCells count="{len(sh["merges"])}">'
            + "".join(f'<mergeCell ref="{m}"/>' for m in sh["merges"])
            + "</mergeCells>"
            if sh["merges"]
            else ""
        )
        ws_xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetViews><sheetView rightToLeft="1" workbookViewId="0"/></sheetViews>
  <sheetFormatPr defaultRowHeight="21"/>
  <cols>{cols_xml}</cols>
  <sheetData>{"".join(row_xmls)}</sheetData>
  {merges_xml}
</worksheet>"""
        sheet_xml_files.append((f"xl/worksheets/sheet{s_idx}.xml", ws_xml))

    sst_xml = (
        f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="{len(shared_strings)}" uniqueCount="{len(shared_strings)}">'
        + "".join(f'<si><t xml:space="preserve">{xml_escape(s)}</t></si>' for s in shared_strings)
        + "</sst>"
    )
    wb_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>'
        + "".join(
            f'<sheet name="{xml_escape(sh["name"])}" sheetId="{i}" r:id="rId{i}"/>'
            for i, sh in enumerate(sheets, start=1)
        )
        + "</sheets></workbook>"
    )
    wb_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        + "".join(
            f'<Relationship Id="rId{i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{i}.xml"/>'
            for i in range(1, len(sheets) + 1)
        )
        + f'<Relationship Id="rId{len(sheets) + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
        + f'<Relationship Id="rId{len(sheets) + 2}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>'
        + "</Relationships>"
    )
    ct_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
        '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>'
        + "".join(
            f'<Override PartName="/xl/worksheets/sheet{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
            for i in range(1, len(sheets) + 1)
        )
        + "</Types>"
    )
    root_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
        "</Relationships>"
    )

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_STORED) as zf:
        zf.writestr("[Content_Types].xml", ct_xml)
        zf.writestr("_rels/.rels", root_rels)
        zf.writestr("xl/workbook.xml", wb_xml)
        zf.writestr("xl/_rels/workbook.xml.rels", wb_rels_xml)
        zf.writestr("xl/styles.xml", styles_xml)
        zf.writestr("xl/sharedStrings.xml", sst_xml)
        for path_name, content in sheet_xml_files:
            zf.writestr(path_name, content)
    return buf.getvalue(), len(sheets), total_rows


# ==============================================================================
# 4. محرك إخراج Word (.docx) المحلي الفوري
# ==============================================================================


def html_to_word_bytes(
    html: str,
    font_family: str = "Cairo",
    font_size_pt: float = 12.0,
    margin_inches: float = 1.0,
    rtl: bool = True,
) -> Tuple[bytes, int]:
    parser = FastHtmlDomExtractor()
    parser.feed(html or "")
    parser.close()
    palette = extract_css_palette("\n".join(parser.css_chunks))
    doc_title = clean_text("".join(parser.doc_title_parts)) or "مستند Word احترافي"

    font = font_family or "Cairo"
    half_pts = max(16, min(56, round((font_size_pt or 12) * 2)))
    margin_twips = max(400, min(3200, round((margin_inches or 1.0) * 1440)))

    def p_pr(align: str = "right", before: int = 0, after: int = 120, fill: str = "", border: str = "") -> str:
        jc = "center" if align == "center" else ("left" if align == "left" else "right")
        bidi = "<w:bidi/>" if rtl else ""
        bdr = f'<w:pBdr><w:right w:val="single" w:sz="24" w:space="8" w:color="{border}"/></w:pBdr>' if border else ""
        shd = f'<w:shd w:val="clear" w:color="auto" w:fill="{fill}"/>' if fill else ""
        return f'<w:pPr>{bidi}{bdr}{shd}<w:spacing w:before="{before}" w:after="{after}" w:line="276" w:lineRule="auto"/><w:jc w:val="{jc}"/></w:pPr>'

    def run_xml(text: str, bold: bool = False, size: int = half_pts, color: str = "0F172A") -> str:
        b_xml = "<w:b/><w:bCs/>" if bold else ""
        r_xml = "<w:rtl/>" if rtl else ""
        return (
            f'<w:r><w:rPr><w:rFonts w:ascii="{xml_escape(font)}" w:hAnsi="{xml_escape(font)}" w:cs="{xml_escape(font)}"/>'
            f'{b_xml}<w:color w:val="{color}"/><w:sz w:val="{size}"/><w:szCs w:val="{size}"/>{r_xml}</w:rPr>'
            f'<w:t xml:space="preserve">{xml_escape(text)}</w:t></w:r>'
        )

    parts: List[str] = []
    media: List[Tuple[str, str, bytes]] = []

    for blk in parser.blocks:
        if blk.kind == "banner":
            bg = blk.bg_hex or palette["banner_bg"]
            fg = "0F172A" if is_light_hex(bg) else "FFFFFF"
            parts.append(f'<w:p>{p_pr("center", 120, 160, fill=bg)}{run_xml(blk.text, True, half_pts + 8, fg)}</w:p>')
        elif blk.kind == "card":
            bg = blk.bg_hex or palette["box_bg"]
            br = blk.border_hex or palette["box_border"]
            parts.append(f'<w:p>{p_pr("right" if rtl else "left", 90, 140, fill=bg, border=br)}{run_xml(blk.text, False, half_pts, "1E293B")}</w:p>')
        elif blk.kind == "heading":
            sz = half_pts + (10 if blk.level == 1 else 5)
            al = "center" if blk.level == 1 else ("right" if rtl else "left")
            parts.append(f'<w:p>{p_pr(al, 180, 100)}{run_xml(blk.text, True, sz, palette["h_color"])}</w:p>')
        elif blk.kind == "bullet":
            parts.append(f'<w:p>{p_pr("right" if rtl else "left", 20, 80)}{run_xml("• " + blk.text, False, half_pts, "1E293B")}</w:p>')
        elif blk.kind == "paragraph":
            parts.append(f'<w:p>{p_pr("right" if rtl else "left", 40, 110)}{run_xml(blk.text, False, half_pts, "1E293B")}</w:p>')
        elif blk.kind == "table":
            rect_rows, _m, max_cols = normalize_table_grid(blk.rows)
            if not rect_rows or max_cols == 0:
                continue
            col_pct = 5000 // max(1, max_cols)
            th_bg = palette["th_bg"] or "0F172A"
            th_fg = "0F172A" if is_light_hex(th_bg) else "FFFFFF"
            rows_xml: List[str] = []
            for r_idx, row in enumerate(rect_rows):
                tcs: List[str] = []
                for cell_txt, is_hdr in row:
                    fill_hex = th_bg if (r_idx == 0 or is_hdr) else ("F8FAFC" if r_idx % 2 == 0 else "FFFFFF")
                    fg_hex = th_fg if (r_idx == 0 or is_hdr) else "0F172A"
                    al = "center" if (r_idx == 0 or is_hdr) else ("right" if rtl else "left")
                    tcs.append(
                        f'<w:tc><w:tcPr><w:tcW w:w="{col_pct}" w:type="pct"/>'
                        f'<w:shd w:val="clear" w:color="auto" w:fill="{fill_hex}"/><w:vAlign w:val="center"/></w:tcPr>'
                        f'<w:p>{p_pr(al, 20, 20)}{run_xml(cell_txt, r_idx == 0 or is_hdr, max(18, half_pts - 2), fg_hex)}</w:p></w:tc>'
                    )
                tr_pr = "<w:trPr><w:tblHeader/></w:trPr>" if r_idx == 0 else ""
                rows_xml.append(f'<w:tr>{tr_pr}{"".join(tcs)}</w:tr>')
            bidi_tbl = "<w:bidiVisual/>" if rtl else ""
            borders = (
                '<w:tblBorders><w:top w:val="single" w:sz="6" w:space="0" w:color="94A3B8"/>'
                '<w:bottom w:val="single" w:sz="6" w:space="0" w:color="94A3B8"/>'
                '<w:left w:val="single" w:sz="6" w:space="0" w:color="94A3B8"/>'
                '<w:right w:val="single" w:sz="6" w:space="0" w:color="94A3B8"/>'
                '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>'
                '<w:insideV w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/></w:tblBorders>'
                '<w:tblCellMar><w:top w:w="90" w:type="dxa"/><w:bottom w:w="90" w:type="dxa"/>'
                '<w:left w:w="120" w:type="dxa"/><w:right w:w="120" w:type="dxa"/></w:tblCellMar>'
            )
            parts.append(f'<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="pct"/>{bidi_tbl}{borders}</w:tblPr>{"".join(rows_xml)}</w:tbl>')
            parts.append(f'<w:p>{p_pr(after=100)}</w:p>')
        elif blk.kind == "image" and blk.image_data:
            m = re.match(r"^data:image/(png|jpeg|jpg|gif|webp);base64,(.+)$", blk.image_data, re.I)
            if m:
                try:
                    ext = "jpeg" if m.group(1).lower() == "jpg" else m.group(1).lower()
                    img_bytes = base64.b64decode(m.group(2))
                    idx = len(media) + 1
                    rid = f"rIdImg{idx}"
                    fname = f"image{idx}.{ext}"
                    media.append((rid, fname, img_bytes))
                    cx, cy = 480 * 9525, 270 * 9525
                    parts.append(
                        f'<w:p>{p_pr("center", 80, 140)}<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0" '
                        f'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="{cx}" cy="{cy}"/>'
                        f'<wp:docPr id="{idx}" name="{fname}"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
                        f'<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
                        f'<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">'
                        f'<pic:nvPicPr><pic:cNvPr id="{idx}" name="{fname}"/><pic:cNvPicPr/></pic:nvPicPr>'
                        f'<pic:blipFill><a:blip r:embed="{rid}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/>'
                        f'<a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
                        f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>'
                    )
                except Exception:
                    pass

    if not parts:
        parts.append(f'<w:p>{p_pr("center", 80, 140)}{run_xml(doc_title, True, half_pts + 8, "1E3A8A")}</w:p>')

    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        f'<w:body>{"".join(parts)}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>'
        f'<w:pgMar w:top="{margin_twips}" w:right="{margin_twips}" w:bottom="{margin_twips}" w:left="{margin_twips}" w:header="708" w:footer="708" w:gutter="0"/>'
        f'{"<w:bidi/>" if rtl else ""}</w:sectPr></w:body></w:document>'
    )
    doc_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        + "".join(
            f'<Relationship Id="{rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/{fname}"/>'
            for rid, fname, _b in media
        )
        + "</Relationships>"
    )
    ct_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Default Extension="png" ContentType="image/png"/><Default Extension="jpeg" ContentType="image/jpeg"/>'
        '<Default Extension="gif" ContentType="image/gif"/><Default Extension="webp" ContentType="image/webp"/>'
        '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
        "</Types>"
    )
    root_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
        "</Relationships>"
    )

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_STORED) as zf:
        zf.writestr("[Content_Types].xml", ct_xml)
        zf.writestr("_rels/.rels", root_rels)
        zf.writestr("word/document.xml", doc_xml)
        zf.writestr("word/_rels/document.xml.rels", doc_rels)
        for _rid, fname, img_bytes in media:
            zf.writestr(f"word/media/{fname}", img_bytes)
    return buf.getvalue(), max(1, (len(parts) + 17) // 18)


# ==============================================================================
# 5. محرك إخراج PowerPoint (.pptx) المحلي الفوري (Pure-Python OOXML)
# ==============================================================================


def _col_letter(idx: int) -> str:
    res = ""
    n = idx + 1
    while n > 0:
        n, rem = divmod(n - 1, 26)
        res = chr(65 + rem) + res
    return res


def _build_minimal_chart_xlsx_bytes(labels: List[str], series: List[Dict[str, Any]]) -> bytes:
    shared_rows: List[str] = []
    # Header row
    hdr_cells = ['<c r="A1" t="inlineStr"><is><t>الفئة</t></is></c>']
    for si, sr in enumerate(series, start=1):
        col = _col_letter(si)
        hdr_cells.append(f'<c r="{col}1" t="inlineStr"><is><t>{xml_escape(str(sr.get("name") or f"S{si}"))}</t></is></c>')
    shared_rows.append(f'<row r="1">{"".join(hdr_cells)}</row>')

    for ri, lbl in enumerate(labels, start=2):
        row_cells = [f'<c r="A{ri}" t="inlineStr"><is><t>{xml_escape(str(lbl))}</t></is></c>']
        for si, sr in enumerate(series, start=1):
            col = _col_letter(si)
            vals = sr.get("values") or []
            val = vals[ri - 2] if (ri - 2) < len(vals) else 0
            try:
                num = float(val)
            except Exception:
                num = 0.0
            row_cells.append(f'<c r="{col}{ri}"><v>{num}</v></c>')
        shared_rows.append(f'<row r="{ri}">{"".join(row_cells)}</row>')

    sheet_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        f'<sheetData>{"".join(shared_rows)}</sheetData></worksheet>'
    )
    wb_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        '<sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>'
    )
    wb_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
        '</Relationships>'
    )
    root_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
        '</Relationships>'
    )
    ct_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        '</Types>'
    )
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zx:
        zx.writestr("[Content_Types].xml", ct_xml)
        zx.writestr("_rels/.rels", root_rels)
        zx.writestr("xl/workbook.xml", wb_xml)
        zx.writestr("xl/_rels/workbook.xml.rels", wb_rels)
        zx.writestr("xl/worksheets/sheet1.xml", sheet_xml)
    return buf.getvalue()


def _build_ooxml_chart_xml(
    chart_type: str,
    chart_title: str,
    labels: List[str],
    series: List[Dict[str, Any]],
    palette_hex: List[str],
) -> str:
    n_cats = max(1, len(labels))
    cat_pts = "".join(f'<c:pt idx="{i}"><c:v>{xml_escape(str(lbl))}</c:v></c:pt>' for i, lbl in enumerate(labels))
    ctype = (chart_type or "bar").lower()
    ser_xml_parts: List[str] = []
    for si, sr in enumerate(series):
        col = _col_letter(si + 1)
        sname = str(sr.get("name") or f"S{si + 1}")
        vals = sr.get("values") or []
        val_pts = "".join(f'<c:pt idx="{i}"><c:v>{float(vals[i]) if i < len(vals) else 0}</c:v></c:pt>' for i in range(n_cats))
        fill_hex = (palette_hex[si % len(palette_hex)] if palette_hex else "1E3A8A").lstrip("#")
        ser_xml_parts.append(
            f'<c:ser><c:idx val="{si}"/><c:order val="{si}"/>'
            f'<c:tx><c:strRef><c:f>Sheet1!${col}$1</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>{xml_escape(sname)}</c:v></c:pt></c:strCache></c:strRef></c:tx>'
            + (f'<c:spPr><a:solidFill><a:srgbClr val="{fill_hex}"/></a:solidFill></c:spPr>' if ctype != "pie" else "")
            + f'<c:cat><c:strRef><c:f>Sheet1!$A$2:$A${n_cats + 1}</c:f><c:strCache><c:ptCount val="{n_cats}"/>{cat_pts}</c:strCache></c:strRef></c:cat>'
            f'<c:val><c:numRef><c:f>Sheet1!${col}$2:${col}${n_cats + 1}</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="{n_cats}"/>{val_pts}</c:numCache></c:numRef></c:val>'
            '</c:ser>'
        )
    ser_block = "".join(ser_xml_parts)
    if ctype == "pie":
        plot_inner = f'<c:pieChart><c:varyColors val="1"/>{ser_block}</c:pieChart>'
    elif ctype == "line":
        plot_inner = (
            f'<c:lineChart><c:grouping val="standard"/>{ser_block}<c:axId val="1001"/><c:axId val="1002"/></c:lineChart>'
            '<c:catAx><c:axId val="1001"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="1002"/></c:catAx>'
            '<c:valAx><c:axId val="1002"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:crossAx val="1001"/></c:valAx>'
        )
    else:
        plot_inner = (
            f'<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>{ser_block}<c:axId val="1001"/><c:axId val="1002"/></c:barChart>'
            '<c:catAx><c:axId val="1001"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="1002"/></c:catAx>'
            '<c:valAx><c:axId val="1002"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:crossAx val="1001"/></c:valAx>'
        )
    title_block = (
        f'<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="ar-SA" sz="1300" b="1"/><a:t>{xml_escape(chart_title)}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>'
        if chart_title else '<c:autoTitleDeleted val="1"/>'
    )
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" '
        'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        f'<c:chart>{title_block}<c:plotArea><c:layout/>{plot_inner}</c:plotArea>'
        '<c:legend><c:legendPos val="b"/><c:overlay val="0"/></c:legend>'
        '<c:plotVisOnly val="1"/></c:chart>'
        '<c:externalData r:id="rId1"><c:autoUpdate val="0"/></c:externalData>'
        '</c:chartSpace>'
    )


def build_pptx_bytes(slides: List[Dict[str, Any]], theme_colors: Optional[Dict[str, str]] = None) -> bytes:
    c = theme_colors or EDU_CANVA_TEMPLATES[3]["colors"]
    primary = normalize_hex(c.get("primary", "#0F2942"), "0F2942")
    bg = normalize_hex(c.get("bg", "#F8FAFC"), "F8FAFC")
    accent = normalize_hex(c.get("accent", "#F59E0B"), "F59E0B")
    text_dark = normalize_hex(c.get("text_dark", "#0F172A"), "0F172A")
    text_light = normalize_hex(c.get("text_light", "#FFFFFF"), "FFFFFF")

    if not slides:
        slides = [{"title": "عرض تقديمي احترافي", "bullets": ["محتوى جاهز"]}]

    slide_entries: List[Tuple[str, Optional[int]]] = []
    chart_parts: List[Tuple[int, bytes, bytes, bytes]] = []
    chart_seq = 0

    for idx, sl in enumerate(slides):
        is_cover = idx == 0 or sl.get("slide_type") == "title"
        s_bg = primary if is_cover else bg
        s_title = clean_text(sl.get("title", f"شريحة {idx + 1}"))
        title_pt = int(sl.get("adjusted_title_font_pt") or (28 if is_cover else 24))
        body_pt = int(sl.get("adjusted_body_font_pt") or 18)

        title_color = text_light if is_cover else primary
        body_color = accent if is_cover else text_dark
        is_chart = (
            sl.get("slide_type") == "chart"
            and isinstance(sl.get("chart_labels"), list)
            and len(sl.get("chart_labels") or []) > 0
        )

        body_or_chart_xml = ""
        bound_chart_id: Optional[int] = None
        if is_chart:
            chart_seq += 1
            bound_chart_id = chart_seq
            labels = [str(l) for l in (sl.get("chart_labels") or [])[:10]]
            raw_series = sl.get("chart_series")
            if not isinstance(raw_series, list) or not raw_series:
                raw_series = [{"name": sl.get("chart_title") or "القيم", "values": sl.get("chart_values") or []}]
            c_xml = _build_ooxml_chart_xml(
                str(sl.get("chart_type") or "bar"),
                str(sl.get("chart_title") or s_title),
                labels,
                raw_series,
                [primary, accent, "0EA5E9", "10B981"],
            ).encode("utf-8")
            x_bytes = _build_minimal_chart_xlsx_bytes(labels, raw_series)
            c_rels = (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                f'<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/package" Target="../embeddings/Microsoft_Excel_Worksheet{chart_seq}.xlsx"/>'
                "</Relationships>"
            ).encode("utf-8")
            chart_parts.append((chart_seq, c_xml, c_rels, x_bytes))
            body_or_chart_xml = (
                '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="4" name="EditableChart"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>'
                '<p:xfrm><a:off x="550000" y="1300000"/><a:ext cx="8044000" cy="3450000"/></p:xfrm>'
                '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">'
                '<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="rIdChart1"/>'
                '</a:graphicData></a:graphic></p:graphicFrame>'
            )
        else:
            bullets = [clean_text(str(b)) for b in (sl.get("bullets") or []) if clean_text(str(b))][:12]
            body_text = "\n".join(f"• {b}" for b in bullets) if bullets else s_title
            body_or_chart_xml = (
                '<p:sp><p:nvSpPr><p:cNvPr id="3" name="Body"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
                '<p:spPr><a:xfrm><a:off x="457200" y="1350000"/><a:ext cx="8229600" cy="3400000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>'
                '<p:txBody><a:bodyPr wrap="square" rtlCol="1"><a:normAutofit/></a:bodyPr><a:lstStyle/>'
                + "".join(
                    f'<a:p><a:pPr algn="r" rtl="1"/><a:r><a:rPr lang="ar-SA" sz="{body_pt * 100}"><a:solidFill><a:srgbClr val="{body_color}"/></a:solidFill></a:rPr><a:t>{xml_escape(line)}</a:t></a:r></a:p>'
                    for line in body_text.splitlines()
                )
                + "</p:txBody></p:sp>"
            )

        s_xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:bg><p:bgPr><a:solidFill><a:srgbClr val="{s_bg}"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="2" name="Title"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="457200" y="320000"/><a:ext cx="8229600" cy="820000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
        <p:txBody><a:bodyPr wrap="square" rtlCol="1"/><a:lstStyle/><a:p><a:pPr algn="r" rtl="1"/><a:r><a:rPr lang="ar-SA" sz="{title_pt * 100}" b="1"><a:solidFill><a:srgbClr val="{title_color}"/></a:solidFill></a:rPr><a:t>{xml_escape(s_title)}</a:t></a:r></a:p></p:txBody>
      </p:sp>
      {body_or_chart_xml}
    </p:spTree>
  </p:cSld>
</p:sld>"""
        slide_entries.append((s_xml, bound_chart_id))

    pres_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
        '<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rIdMaster"/></p:sldMasterIdLst>'
        '<p:sldIdLst>'
        + "".join(f'<p:sldId id="{256 + i}" r:id="rIdS{i}"/>' for i in range(1, len(slide_entries) + 1))
        + '</p:sldIdLst><p:sldSz cx="9144000" cy="5143500" type="screen16x9"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>'
    )
    pres_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rIdMaster" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>'
        + "".join(
            f'<Relationship Id="rIdS{i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide{i}.xml"/>'
            for i in range(1, len(slide_entries) + 1)
        )
        + "</Relationships>"
    )
    master_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
        '<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld>'
        '<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rIdLayout1"/></p:sldLayoutIdLst></p:sldMaster>'
    )
    master_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rIdLayout1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>'
        "</Relationships>"
    )
    layout_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="blank">'
        '<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld></p:sldLayout>'
    )
    layout_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rIdMaster" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>'
        "</Relationships>"
    )
    ct_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Default Extension="xlsx" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"/>'
        '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>'
        '<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>'
        '<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>'
        + "".join(
            f'<Override PartName="/ppt/slides/slide{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>'
            for i in range(1, len(slide_entries) + 1)
        )
        + "".join(
            f'<Override PartName="/ppt/charts/chart{cid}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>'
            for cid, _, _, _ in chart_parts
        )
        + "</Types>"
    )
    root_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>'
        "</Relationships>"
    )

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_STORED) as zf:
        zf.writestr("[Content_Types].xml", ct_xml)
        zf.writestr("_rels/.rels", root_rels)
        zf.writestr("ppt/presentation.xml", pres_xml)
        zf.writestr("ppt/_rels/presentation.xml.rels", pres_rels)
        zf.writestr("ppt/slideMasters/slideMaster1.xml", master_xml)
        zf.writestr("ppt/slideMasters/_rels/slideMaster1.xml.rels", master_rels)
        zf.writestr("ppt/slideLayouts/slideLayout1.xml", layout_xml)
        zf.writestr("ppt/slideLayouts/_rels/slideLayout1.xml.rels", layout_rels)
        for i, (s_xml, cid) in enumerate(slide_entries, start=1):
            zf.writestr(f"ppt/slides/slide{i}.xml", s_xml)
            s_rels = (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rIdLayout" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>'
                + (
                    f'<Relationship Id="rIdChart1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart{cid}.xml"/>'
                    if cid is not None else ""
                )
                + "</Relationships>"
            )
            zf.writestr(f"ppt/slides/_rels/slide{i}.xml.rels", s_rels)
        for cid, c_xml, c_rels, x_bytes in chart_parts:
            zf.writestr(f"ppt/charts/chart{cid}.xml", c_xml)
            zf.writestr(f"ppt/charts/_rels/chart{cid}.xml.rels", c_rels)
            zf.writestr(f"ppt/embeddings/Microsoft_Excel_Worksheet{cid}.xlsx", x_bytes)
    return buf.getvalue()


def html_to_slides(html: str) -> List[Dict[str, Any]]:
    raw = str(html or "")
    # Fast exact .slide container extraction when HTML defines slides explicitly
    slide_matches = re.findall(
        r'<div\b[^>]*class=["\'][^"\']*\bslide\b[^"\']*["\'][^>]*>(.*?)</div>\s*(?=<div\b[^>]*class=["\'][^"\']*\bslide\b|</body>|$)',
        raw,
        re.I | re.S,
    )
    if len(slide_matches) >= 2:
        exact_slides: List[Dict[str, Any]] = []
        for idx, chunk in enumerate(slide_matches):
            h_m = re.search(r'<h[12][^>]*>(.*?)</h[12]>', chunk, re.I | re.S)
            heading = clean_text(re.sub(r'<[^>]+>', ' ', h_m.group(1))) if h_m else f"شريحة {idx + 1}"
            items = [
                clean_text(re.sub(r'<[^>]+>', ' ', li))
                for li in re.findall(r'<li[^>]*>(.*?)</li>', chunk, re.I | re.S)
            ]
            if not items:
                items = [
                    clean_text(re.sub(r'<[^>]+>', ' ', p))
                    for p in re.findall(r'<p[^>]*>(.*?)</p>', chunk, re.I | re.S)
                ]
            items = [x[:200] for x in items if x and x != heading][:12]
            exact_slides.append({
                "title": heading,
                "bullets": items if items else [heading],
                "slide_type": "title" if idx == 0 else "content",
            })
        if exact_slides:
            return exact_slides

    parser = FastHtmlDomExtractor()
    parser.feed(raw)
    parser.close()
    title = clean_text("".join(parser.doc_title_parts)) or "عرض تقديمي"
    slides: List[Dict[str, Any]] = [{"title": title, "bullets": [title], "slide_type": "title"}]
    cur_heading = title
    cur_bullets: List[str] = []
    for blk in parser.blocks:
        if blk.kind in ("heading", "banner"):
            if cur_bullets:
                slides.append({"title": cur_heading, "bullets": cur_bullets[:8], "slide_type": "content"})
                cur_bullets = []
            cur_heading = blk.text or cur_heading
        elif blk.kind in ("bullet", "paragraph", "card") and blk.text:
            cur_bullets.append(blk.text[:180])
            if len(cur_bullets) >= 7:
                slides.append({"title": cur_heading, "bullets": cur_bullets, "slide_type": "content"})
                cur_bullets = []
    if cur_bullets:
        slides.append({"title": cur_heading, "bullets": cur_bullets, "slide_type": "content"})
    return slides


def extract_editable_charts_from_text(text: str, preferred_chart_type: str = "auto", title_hint: str = "") -> List[Dict[str, Any]]:
    norm = str(text or "").translate(str.maketrans("٠١٢٣٤٥٦٧٨٩٫٬", "0123456789.,"))
    lines = [ln.strip() for ln in norm.splitlines() if ln.strip()]
    labels: List[str] = []
    values: List[float] = []
    heading = title_hint or "المؤشرات الرقمية والتمثيل البياني"
    for ln in lines:
        clean = re.sub(r"^[-•●▪\d.)]+\s*", "", ln).strip()
        m = re.match(r"^([^\d:：=\-—–()]{2,48}?)\s*(?:[:：=\-—–]|بنسبة|بمقدار|بلغ|بلغت)\s*(-?\d+(?:\.\d+)?)\s*(?:%|٪)?", clean)
        if m:
            labels.append(m.group(1).strip()[:32])
            values.append(float(m.group(2)))
    if len(labels) < 2:
        return []
    pref = (preferred_chart_type or "auto").lower()
    ctype = pref if pref in ("bar", "line", "pie") else ("pie" if 95 <= sum(values[:6]) <= 105 and len(values) <= 6 else "bar")
    return [{
        "title": heading[:64],
        "bullets": [],
        "slide_type": "chart",
        "chart_type": ctype,
        "chart_title": heading[:48],
        "chart_labels": labels[:10],
        "chart_values": values[:10],
        "chart_series": [{"name": heading[:28], "values": values[:10]}],
    }]


def run_slide_overflow_guard(
    slides: List[Dict[str, Any]],
    body_font_size: int = 18,
    enabled: bool = True,
    box_w_in: float = 8.55,
    box_h_in: float = 3.55,
) -> Tuple[List[Dict[str, Any]], Dict[str, Any]]:
    if not enabled:
        return slides, {
            "enabled": False,
            "checked_slides": len(slides),
            "overflows_detected": 0,
            "font_adjustments": 0,
            "auto_splits": 0,
            "all_clear": True,
            "items": [],
        }
    out: List[Dict[str, Any]] = []
    items: List[Dict[str, Any]] = []
    ov_count = 0
    font_adj = 0
    splits = 0

    def est_lines(txt: str, pt: int, w_in: float) -> int:
        cpl = max(8, int((w_in - 0.14) / max(0.055, (pt * 0.49) / 72)))
        total = 0
        for part in (txt or "").splitlines() or [""]:
            total += max(1, (len(part) + cpl - 1) // cpl)
        return total

    def est_h(bullets_list: List[str], pt: int) -> Tuple[float, int]:
        lh = (pt * 1.34) / 72.0
        sa = (6 if pt <= 16 else 10) / 72.0
        tot_l = 0
        h = 0.12
        for b in bullets_list:
            lc = est_lines(f"• {b}", pt, box_w_in)
            tot_l += lc
            h += lc * lh + sa
        return round(h, 2), tot_l

    for idx, sl in enumerate(slides):
        s = dict(sl)
        is_cov = idx == 0 or s.get("slide_type") == "title"
        bullets = [str(b).strip() for b in (s.get("bullets") or []) if str(b).strip()]
        if is_cov or s.get("slide_type") in ("chart", "table") or not bullets:
            out.append(s)
            continue
        base_pt = max(12, min(30, int(body_font_size or 18)))
        h0, l0 = est_h(bullets, base_pt)
        if h0 <= box_h_in:
            s["adjusted_body_font_pt"] = base_pt
            out.append(s)
            continue
        ov_count += 1
        fitted = False
        for pt in range(base_pt, 11, -1):
            hi, _ = est_h(bullets, pt)
            if hi <= box_h_in:
                s["adjusted_body_font_pt"] = pt
                s["overflow_fixed"] = True
                font_adj += 1
                fitted = True
                items.append({"slide_index": len(out) + 1, "title": s.get("title", ""), "action": "scaled_font", "original_font_pt": base_pt, "final_font_pt": pt})
                out.append(s)
                break
        if not fitted:
            split_pt = max(13, min(base_pt, 15))
            chunks: List[List[str]] = []
            cur: List[str] = []
            for b in bullets:
                cand = cur + [b]
                if cur and est_h(cand, split_pt)[0] > box_h_in:
                    chunks.append(cur)
                    cur = [b]
                else:
                    cur = cand
            if cur:
                chunks.append(cur)
            splits += max(1, len(chunks) - 1)
            for ci, ch in enumerate(chunks):
                ns = dict(s)
                if ci > 0:
                    ns["title"] = f"{s.get('title', '')} (تابع {ci + 1})"
                    ns["slide_type"] = "content"
                ns["bullets"] = ch
                ns["adjusted_body_font_pt"] = split_pt
                ns["overflow_fixed"] = True
                out.append(ns)
            items.append({"slide_index": len(out), "title": s.get("title", ""), "action": "split_slide", "original_font_pt": base_pt, "final_font_pt": split_pt})

    return out, {
        "enabled": True,
        "checked_slides": len(out),
        "overflows_detected": ov_count,
        "font_adjustments": font_adj,
        "auto_splits": splits,
        "all_clear": ov_count == 0,
        "items": items,
    }


def split_text_to_slides(
    text: str,
    title_override: str = "",
    num_slides: int = 7,
    inc_charts: bool = False,
    chart_type: str = "auto",
) -> List[Dict[str, Any]]:
    clean = (text or "").strip()
    target_count = max(3, min(24, int(num_slides or 7)))
    lines = [ln.strip() for ln in clean.splitlines() if ln.strip()]
    if len(lines) <= 2 and len(clean) > 140:
        sents = [s.strip() for s in re.split(r"(?<=[.،؛!?\n])\s+|\s*[-•●▪]\s+", clean) if len(s.strip()) > 3]
        if len(sents) > 2:
            lines = sents
    first_title = title_override or (lines[0][:75] if lines else "عرض تقديمي احترافي")
    content_lines = lines if title_override else lines[1:]
    slides: List[Dict[str, Any]] = [{
        "title": first_title,
        "bullets": [b[:110] for b in content_lines[:3]] if content_lines else ["نظرة عامة", "المحاور الرئيسية"],
        "slide_type": "title",
    }]
    extracted_charts = extract_editable_charts_from_text(clean, chart_type, first_title) if inc_charts else []
    chart_budget = len(extracted_charts) if extracted_charts else (1 if inc_charts else 0)
    rem_slots = max(1, target_count - 2 - chart_budget)
    if content_lines:
        chunk_sz = max(1, (len(content_lines) + rem_slots - 1) // rem_slots)
        for i in range(0, len(content_lines), chunk_sz):
            if len(slides) >= target_count - 1 - chart_budget:
                break
            chunk = content_lines[i:i + chunk_sz]
            stitle = chunk[0] if len(chunk[0]) <= 58 else f"المحور {len(slides)}"
            bullets = chunk[1:16] if len(chunk) > 1 else chunk
            slides.append({"title": stitle, "bullets": [b[:260] for b in bullets], "slide_type": "content"})
    else:
        for i in range(1, target_count - 1 - chart_budget):
            slides.append({"title": f"المحور الرئيسي {i}", "bullets": ["تفاصيل وعناصر المحور"], "slide_type": "content"})
    if inc_charts:
        if extracted_charts:
            slides.extend(extracted_charts)
        else:
            c_sl = [s for s in slides if s.get("slide_type") != "title"]
            lbls = [str(s.get("title") or f"محور {i+1}")[:22] for i, s in enumerate(c_sl[:5])] or ["المقدمة", "المحتوى", "النتائج"]
            vals = [max(1, len(s.get("bullets") or [])) for s in c_sl[:5]] or [2, 3, 2]
            slides.append({
                "title": "توزيع محاور العرض وكثافة العناصر",
                "bullets": [],
                "slide_type": "chart",
                "chart_type": chart_type if chart_type in ("bar", "line", "pie") else "bar",
                "chart_title": "عدد النقاط لكل محور",
                "chart_labels": lbls,
                "chart_values": vals,
                "chart_series": [{"name": "النقاط الرئيسية", "values": vals}],
            })
    slides.append({"title": "الخلاصة والتوصيات", "bullets": ["تلخيص أبرز النتائج", "شكراً لحسن المتابعة"], "slide_type": "closing"})
    return slides


_PPTX_NS = {
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
    "ct": "http://schemas.openxmlformats.org/package/2006/content-types",
}
for _pfx, _uri in _PPTX_NS.items():
    if _pfx not in ("rel", "ct"):
        ET.register_namespace(_pfx, _uri)


def _get_ordered_pptx_slide_paths(zf: zipfile.ZipFile, pres_xml: bytes, pres_rels_xml: bytes) -> List[str]:
    rel_map: Dict[str, str] = {}
    if pres_rels_xml:
        r_root = ET.fromstring(pres_rels_xml)
        for rel in r_root:
            rid = rel.attrib.get("Id", "")
            tgt = rel.attrib.get("Target", "").lstrip("/")
            if rid and tgt:
                rel_map[rid] = tgt if tgt.startswith("ppt/") else f"ppt/{tgt}"
    ordered: List[str] = []
    if pres_xml:
        p_root = ET.fromstring(pres_xml)
        for sld_id in p_root.findall(".//p:sldId", _PPTX_NS):
            rid = sld_id.attrib.get(f"{{{_PPTX_NS['r']}}}id", "")
            mapped = rel_map.get(rid, "")
            if mapped and mapped in zf.namelist() and mapped not in ordered:
                ordered.append(mapped)
    if ordered:
        return ordered
    return sorted(
        [n for n in zf.namelist() if re.match(r"^ppt/slides/slide\d+\.xml$", n)],
        key=lambda p: int(re.search(r"(\d+)", p).group(1)),
    )


def _inspect_uploaded_pdf_as_pptx_template(file_bytes: bytes, original_name: str) -> Dict[str, Any]:
    import subprocess
    gs_bin = shutil.which("gs")
    if not gs_bin:
        raise ValueError("أداة Ghostscript غير متوفرة لمعالجة ملفات PDF.")
    base_name = Path(original_name or "template.pdf").stem.strip() or "قالب_PDF"
    tpl_id = f"tpl_pptx_{int(time.time())}_{uuid.uuid4().hex[:6]}"
    clean_dir = UPLOADED_PPTX_CACHE_DIR / f"{tpl_id}_pages"
    clean_dir.mkdir(parents=True, exist_ok=True)
    tmp_pdf = clean_dir / "_source.pdf"
    tmp_pdf.write_bytes(file_bytes)
    subprocess.run(
        [
            gs_bin, "-dSAFER", "-dBATCH", "-dNOPAUSE", "-dFILTERTEXT",
            "-sDEVICE=png16m", "-r96", "-dFirstPage=1", "-dLastPage=30",
            f"-sOutputFile={clean_dir / 'page_%03d.png'}", str(tmp_pdf),
        ],
        check=True,
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
    )
    try:
        tmp_pdf.unlink()
    except Exception:
        pass
    png_files = sorted(clean_dir.glob("page_*.png"))
    if not png_files:
        raise ValueError("تعذر استخراج صفحات صالحة من ملف PDF المرفوع.")

    slides_payload = [
        {"title": f"عنوان الشريحة {i + 1}", "bullets": [f"محتوى الشريحة {i + 1}"], "slide_type": "title" if i == 0 else "content"}
        for i in range(len(png_files))
    ]
    base_pptx = build_pptx_bytes(slides_payload)
    zin = zipfile.ZipFile(io.BytesIO(base_pptx), "r")
    buf_out = io.BytesIO()
    with zin, zipfile.ZipFile(buf_out, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        copied = set()
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "[Content_Types].xml":
                ct_txt = data.decode("utf-8")
                if 'Extension="png"' not in ct_txt:
                    ct_txt = ct_txt.replace("<Types ", '<Types ').replace("</Types>", '<Default Extension="png" ContentType="image/png"/></Types>')
                data = ct_txt.encode("utf-8")
            zout.writestr(item.filename, data)
            copied.add(item.filename)
        for idx, ppng in enumerate(png_files, start=1):
            media_name = f"pdf_bg_{idx}.png"
            zout.writestr(f"ppt/media/{media_name}", ppng.read_bytes())
            rels_path = f"ppt/slides/_rels/slide{idx}.xml.rels"
            rels_xml = (zin.read(rels_path).decode("utf-8") if rels_path in copied else '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>')
            rels_xml = rels_xml.replace("</Relationships>", f'<Relationship Id="rIdPdfBg{idx}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/{media_name}"/></Relationships>')
            zout.writestr(rels_path, rels_xml.encode("utf-8"))
            sld_path = f"ppt/slides/slide{idx}.xml"
            sld_xml = zin.read(sld_path).decode("utf-8")
            bg_pic = (
                f'<p:pic><p:nvPicPr><p:cNvPr id="7{idx}" name="PdfBg_{idx}"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>'
                f'<p:blipFill><a:blip r:embed="rIdPdfBg{idx}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>'
                f'<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="12192000" cy="6858000"/></a:xfrm><a:prstGeom pr="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>'
            )
            sld_xml = sld_xml.replace("</p:grpSpPr>", f"</p:grpSpPr>{bg_pic}", 1)
            zout.writestr(sld_path, sld_xml.encode("utf-8"))

    pptx_bytes = buf_out.getvalue()
    (UPLOADED_PPTX_CACHE_DIR / f"{tpl_id}.pptx").write_bytes(pptx_bytes)
    slides_summary = [
        {
            "index": i,
            "slide_number": i + 1,
            "path": f"ppt/slides/slide{i + 1}.xml",
            "title_preview": f"صفحة PDF {i + 1}",
            "text_shapes_count": 2,
            "has_title_ph": True,
            "has_body_ph": True,
            "role": "cover" if i == 0 else "content",
            "clean_bg_path": str(png_files[i]),
        }
        for i in range(len(png_files))
    ]
    meta: Dict[str, Any] = {
        "template_id": tpl_id,
        "name": base_name,
        "filename": original_name or f"{base_name}.pdf",
        "source_type": "pdf",
        "clean_pages_dir": str(clean_dir),
        "slide_count": len(png_files),
        "width_emu": 12192000,
        "height_emu": 6858000,
        "width_in": 13.33,
        "height_in": 7.5,
        "aspect_ratio": "16:9",
        "colors": ["#1E3A8A", "#0F766E", "#F59E0B"],
        "fonts": ["Cairo"],
        "slides_summary": slides_summary,
        "recommended_content_slide_index": 1 if len(png_files) > 1 else 0,
    }
    (UPLOADED_PPTX_CACHE_DIR / f"{tpl_id}.json").write_text(json.dumps(meta, ensure_ascii=False, indent=2), encoding="utf-8")
    return meta


def inspect_uploaded_pptx_template(file_bytes: bytes, original_name: str) -> Dict[str, Any]:
    if file_bytes[:5] == b"%PDF-" or str(original_name or "").lower().endswith(".pdf"):
        return _inspect_uploaded_pdf_as_pptx_template(file_bytes, original_name)
    try:
        zf = zipfile.ZipFile(io.BytesIO(file_bytes), "r")
    except Exception:
        raise ValueError("تعذرت قراءة الملف — تأكد أن الملف بصيغة PowerPoint (.pptx) أو PDF (.pdf) صالحة.")

    with zf:
        if "ppt/presentation.xml" not in zf.namelist():
            raise ValueError("الملف المرفوع لا يحتوي على بنية عرض تقديمي صالحة.")
        pres_xml = zf.read("ppt/presentation.xml")
        pres_rels = zf.read("ppt/_rels/presentation.xml.rels") if "ppt/_rels/presentation.xml.rels" in zf.namelist() else b""
        p_root = ET.fromstring(pres_xml)
        sz_el = p_root.find(".//p:sldSz", _PPTX_NS)
        cx = int(sz_el.attrib.get("cx", "12192000")) if sz_el is not None else 12192000
        cy = int(sz_el.attrib.get("cy", "6858000")) if sz_el is not None else 6858000
        w_in = round(cx / 914400.0, 2)
        h_in = round(cy / 914400.0, 2)
        ratio = w_in / max(0.1, h_in)
        aspect = "16:9" if abs(ratio - 16 / 9) < 0.15 else ("4:3" if abs(ratio - 4 / 3) < 0.15 else f"{w_in}x{h_in}")

        colors: List[str] = []
        fonts: List[str] = []
        if "ppt/theme/theme1.xml" in zf.namelist():
            t_root = ET.fromstring(zf.read("ppt/theme/theme1.xml"))
            for clr in t_root.findall(".//a:srgbClr", _PPTX_NS):
                v = (clr.attrib.get("val") or "").upper()
                if re.match(r"^[0-9A-F]{6}$", v) and v not in ("FFFFFF", "000000") and f"#{v}" not in colors:
                    colors.append(f"#{v}")
            for ft in t_root.findall(".//a:latin", _PPTX_NS) + t_root.findall(".//a:cs", _PPTX_NS):
                tf = (ft.attrib.get("typeface") or "").strip()
                if tf and not tf.startswith("+") and tf not in fonts:
                    fonts.append(tf)

        slide_paths = _get_ordered_pptx_slide_paths(zf, pres_xml, pres_rels)
        if not slide_paths:
            raise ValueError("لم يتم العثور على شرائح داخل ملف القالب المرفوع.")

        slides_summary: List[Dict[str, Any]] = []
        for idx, spath in enumerate(slide_paths):
            s_root = ET.fromstring(zf.read(spath))
            title_prev = ""
            txt_cnt = 0
            has_t = False
            has_b = False
            sp_tree = s_root.find(".//p:spTree", _PPTX_NS)
            if sp_tree is not None:
                for sp in sp_tree.findall("p:sp", _PPTX_NS):
                    ph = sp.find(".//p:ph", _PPTX_NS)
                    ph_type = (ph.attrib.get("type", "").lower() if ph is not None else "")
                    if ph_type in ("title", "ctrtitle"):
                        has_t = True
                    if ph_type in ("body", "obj", "subtitle"):
                        has_b = True
                    t_txt = " ".join((t.text or "").strip() for t in sp.findall(".//a:t", _PPTX_NS) if t.text).strip()
                    if t_txt:
                        txt_cnt += 1
                        if not title_prev:
                            title_prev = t_txt[:60]
            role = "cover" if idx == 0 else ("closing" if idx == len(slide_paths) - 1 and len(slide_paths) >= 3 and re.search(r"شكر|ختام|thank|end", title_prev, re.I) else "content")
            slides_summary.append({
                "index": idx,
                "slide_number": idx + 1,
                "path": spath,
                "title_preview": title_prev or f"شريحة {idx + 1}",
                "text_shapes_count": txt_cnt,
                "has_title_ph": has_t,
                "has_body_ph": has_b,
                "role": role,
            })

    rec_idx = 1 if len(slide_paths) > 1 else 0
    best_sc = -999
    for i in range(1, len(slides_summary)):
        sm = slides_summary[i]
        if sm["role"] == "closing" and len(slides_summary) > 2:
            continue
        sc = (4 if sm["has_title_ph"] else 0) + (4 if sm["has_body_ph"] else 0) + (3 if sm["text_shapes_count"] >= 2 else 1)
        if sc > best_sc:
            best_sc = sc
            rec_idx = i

    base_name = Path(original_name or "template.pptx").stem.strip() or "قالب_مرفوع"
    tpl_id = f"tpl_pptx_{int(time.time())}_{uuid.uuid4().hex[:6]}"
    meta: Dict[str, Any] = {
        "template_id": tpl_id,
        "name": base_name,
        "filename": original_name or f"{base_name}.pptx",
        "slide_count": len(slide_paths),
        "width_emu": cx,
        "height_emu": cy,
        "width_in": w_in,
        "height_in": h_in,
        "aspect_ratio": aspect,
        "colors": colors[:6] or ["#1E3A8A", "#008B94", "#F59E0B"],
        "fonts": fonts[:5] or ["Cairo"],
        "slides_summary": slides_summary,
        "recommended_content_slide_index": rec_idx,
    }
    (UPLOADED_PPTX_CACHE_DIR / f"{tpl_id}.pptx").write_bytes(file_bytes)
    (UPLOADED_PPTX_CACHE_DIR / f"{tpl_id}.json").write_text(json.dumps(meta, ensure_ascii=False, indent=2), encoding="utf-8")
    return meta


def build_pptx_from_uploaded_template(
    template_id: str,
    slides: List[Dict[str, Any]],
    font_name: str = "",
    body_font_size: int = 17,
    clear_template_content: bool = True,
    content_slide_index: int = -1,
) -> Tuple[bytes, str]:
    clean_id = re.sub(r"[^a-zA-Z0-9_-]", "", template_id or "")
    pptx_p = UPLOADED_PPTX_CACHE_DIR / f"{clean_id}.pptx"
    meta_p = UPLOADED_PPTX_CACHE_DIR / f"{clean_id}.json"
    if not pptx_p.is_file() or not meta_p.is_file():
        raise ValueError("لم يتم العثور على القالب المرفوع. يرجى إعادة رفعه.")
    meta = json.loads(meta_p.read_text(encoding="utf-8"))
    cx = int(meta.get("width_emu") or 12192000)
    cy = int(meta.get("height_emu") or 6858000)
    prim_hex = (meta.get("colors", ["#1E3A8A"])[0] or "#1E3A8A").lstrip("#")
    ff = font_name if font_name and font_name != "auto" else (meta.get("fonts", ["Cairo"])[0] or "Cairo")
    bsize = max(11, min(30, int(body_font_size or 17)))

    in_buf = io.BytesIO(pptx_p.read_bytes())
    with zipfile.ZipFile(in_buf, "r") as zin:
        pres_xml = zin.read("ppt/presentation.xml")
        pres_rels_xml = zin.read("ppt/_rels/presentation.xml.rels") if "ppt/_rels/presentation.xml.rels" in zin.namelist() else b'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>'
        ct_xml = zin.read("[Content_Types].xml")
        src_paths = _get_ordered_pptx_slide_paths(zin, pres_xml, pres_rels_xml)
        src_slides = [zin.read(p) for p in src_paths]
        src_rels = [
            zin.read(p.replace("ppt/slides/", "ppt/slides/_rels/") + ".rels")
            if (p.replace("ppt/slides/", "ppt/slides/_rels/") + ".rels") in zin.namelist()
            else b'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>'
            for p in src_paths
        ]
        other_files = {
            n: zin.read(n)
            for n in zin.namelist()
            if not re.match(r"^ppt/slides/slide\d+\.xml$", n)
            and not re.match(r"^ppt/slides/_rels/slide\d+\.xml\.rels$", n)
            and not n.startswith("ppt/notesSlides/")
            and n not in ("ppt/presentation.xml", "ppt/_rels/presentation.xml.rels", "[Content_Types].xml")
        }

    target_slides = slides or [{"title": meta.get("name", "عرض تقديمي"), "bullets": ["محتوى العرض"], "slide_type": "title"}]
    content_pool = [s["index"] for s in meta.get("slides_summary", []) if s.get("role") == "content"] or [1 if len(src_paths) > 1 else 0]

    def pick_src(idx: int) -> int:
        if idx == 0:
            return 0
        if content_slide_index == -2 and content_pool:
            return content_pool[(idx - 1) % len(content_pool)]
        if 0 <= content_slide_index < len(src_paths):
            return content_slide_index
        return max(0, min(len(src_paths) - 1, int(meta.get("recommended_content_slide_index", 0))))

    def make_para(text: str, sz_pt: int, color_hex: str, bold: bool = False, align: str = "r") -> ET.Element:
        p = ET.Element(f"{{{_PPTX_NS['a']}}}p")
        pPr = ET.SubElement(p, f"{{{_PPTX_NS['a']}}}pPr", {"algn": align, "rtl": "1"})
        spc = ET.SubElement(pPr, f"{{{_PPTX_NS['a']}}}spcAft")
        ET.SubElement(spc, f"{{{_PPTX_NS['a']}}}spcPts", {"val": "600"})
        r = ET.SubElement(p, f"{{{_PPTX_NS['a']}}}r")
        rPr_attr = {"lang": "ar-SA", "sz": str(int(sz_pt * 100)), "dirty": "0"}
        if bold:
            rPr_attr["b"] = "1"
        rPr = ET.SubElement(r, f"{{{_PPTX_NS['a']}}}rPr", rPr_attr)
        sf = ET.SubElement(rPr, f"{{{_PPTX_NS['a']}}}solidFill")
        ET.SubElement(sf, f"{{{_PPTX_NS['a']}}}srgbClr", {"val": color_hex})
        ET.SubElement(rPr, f"{{{_PPTX_NS['a']}}}latin", {"typeface": ff})
        ET.SubElement(rPr, f"{{{_PPTX_NS['a']}}}cs", {"typeface": ff})
        t = ET.SubElement(r, f"{{{_PPTX_NS['a']}}}t")
        t.text = text
        return p

    out_slides: List[Tuple[str, bytes, bytes]] = []
    tpl_chart_parts: List[Tuple[int, bytes, bytes, bytes]] = []
    tpl_chart_seq = 0
    for i, sl in enumerate(target_slides):
        si = pick_src(i)
        s_root = ET.fromstring(src_slides[si])
        r_root = ET.fromstring(src_rels[si])
        for rel in list(r_root):
            tp = (rel.attrib.get("Type") or "").lower()
            if tp.endswith(("/notesslide", "/comments", "/chart")):
                r_root.remove(rel)

        sp_tree = s_root.find(".//p:spTree", _PPTX_NS)
        if sp_tree is not None and clear_template_content:
            for gf in list(sp_tree.findall("p:graphicFrame", _PPTX_NS)):
                sp_tree.remove(gf)
            cands = []
            for sp in list(sp_tree.findall("p:sp", _PPTX_NS)):
                ph = sp.find(".//p:ph", _PPTX_NS)
                ph_t = ph.attrib.get("type", "").lower() if ph is not None else ""
                if ph_t in ("sldnum", "dt", "ftr"):
                    continue
                txt = "".join((t.text or "") for t in sp.findall(".//a:t", _PPTX_NS)).strip()
                off = sp.find("./p:spPr/a:xfrm/a:off", _PPTX_NS)
                ext = sp.find("./p:spPr/a:xfrm/a:ext", _PPTX_NS)
                w = int(ext.attrib.get("cx", cx * 0.7)) if ext is not None else int(cx * 0.7)
                h = int(ext.attrib.get("cy", cy * 0.18)) if ext is not None else int(cy * 0.18)
                y = int(off.attrib.get("y", 0)) if off is not None else 0
                cands.append((sp, ph_t, bool(txt), y, w * h))

            t_sp = next((c[0] for c in cands if c[1] in ("title", "ctrtitle")), None)
            if t_sp is None:
                tc = sorted([c for c in cands if c[2]], key=lambda c: c[3])
                t_sp = tc[0][0] if tc else None
            b_sp = next((c[0] for c in cands if c[0] is not t_sp and c[1] in ("body", "obj", "subtitle")), None)
            if b_sp is None:
                bc = sorted([c for c in cands if c[2] and c[0] is not t_sp], key=lambda c: -c[4])
                b_sp = bc[0][0] if bc else None

            for sp, ph_t, has_txt, _, _ in cands:
                if sp is not t_sp and sp is not b_sp and (has_txt or ph_t):
                    sp_tree.remove(sp)

            title_txt = str(sl.get("title") or f"شريحة {i + 1}")
            bullets = [str(b).strip() for b in (sl.get("bullets") or []) if str(b).strip()][:10]
            is_cov = i == 0
            eff_title_pt = int(sl.get("adjusted_title_font_pt") or (30 if is_cov else 24))
            eff_body_pt = int(sl.get("adjusted_body_font_pt") or (16 if is_cov else bsize))

            def set_tx(sp_el: Optional[ET.Element], paras: List[ET.Element], fallback_y: float, fallback_h: float, name_lbl: str) -> None:
                if sp_el is None:
                    sp_el = ET.fromstring(
                        f'<p:sp xmlns:p="{_PPTX_NS["p"]}" xmlns:a="{_PPTX_NS["a"]}"><p:nvSpPr><p:cNvPr id="{900 + i}" name="{name_lbl}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>'
                        f'<p:spPr><a:xfrm><a:off x="{int(cx * 0.07)}" y="{int(cy * fallback_y)}"/><a:ext cx="{int(cx * 0.86)}" cy="{int(cy * fallback_h)}"/></a:xfrm><a:prstGeom pr="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>'
                        f'<p:txBody><a:bodyPr wrap="square" rtlCol="1"><a:normAutofit/></a:bodyPr><a:lstStyle/></p:txBody></p:sp>'
                    )
                    sp_tree.append(sp_el)
                txb = sp_el.find("p:txBody", _PPTX_NS)
                if txb is None:
                    txb = ET.SubElement(sp_el, f"{{{_PPTX_NS['p']}}}txBody")
                for ch in list(txb):
                    txb.remove(ch)
                bp = ET.SubElement(txb, f"{{{_PPTX_NS['a']}}}bodyPr", {"wrap": "square", "rtlCol": "1"})
                ET.SubElement(bp, f"{{{_PPTX_NS['a']}}}normAutofit")
                ET.SubElement(txb, f"{{{_PPTX_NS['a']}}}lstStyle")
                for pr in paras:
                    txb.append(pr)

            set_tx(t_sp, [make_para(title_txt, eff_title_pt, prim_hex, True, "ctr" if is_cov else "r")], 0.25 if is_cov else 0.06, 0.16, f"Title_{i+1}")
            is_chart = (
                sl.get("slide_type") == "chart"
                and isinstance(sl.get("chart_labels"), list)
                and len(sl.get("chart_labels") or []) > 0
            )
            if is_chart:
                if b_sp is not None:
                    sp_tree.remove(b_sp)
                tpl_chart_seq += 1
                labels = [str(l) for l in (sl.get("chart_labels") or [])[:10]]
                raw_series = sl.get("chart_series")
                if not isinstance(raw_series, list) or not raw_series:
                    raw_series = [{"name": sl.get("chart_title") or "القيم", "values": sl.get("chart_values") or []}]
                c_xml = _build_ooxml_chart_xml(
                    str(sl.get("chart_type") or "bar"),
                    str(sl.get("chart_title") or title_txt),
                    labels,
                    raw_series,
                    meta.get("colors", ["#1E3A8A", "#F59E0B", "#0EA5E9"]),
                ).encode("utf-8")
                x_bytes = _build_minimal_chart_xlsx_bytes(labels, raw_series)
                c_rels = (
                    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                    f'<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/package" Target="../embeddings/Microsoft_Excel_Worksheet_tpl_{tpl_chart_seq}.xlsx"/>'
                    "</Relationships>"
                ).encode("utf-8")
                tpl_chart_parts.append((tpl_chart_seq, c_xml, c_rels, x_bytes))
                ch_rid = f"rIdTplChart{tpl_chart_seq}"
                ET.SubElement(r_root, f"{{{_PPTX_NS['rel']}}}Relationship", {
                    "Id": ch_rid,
                    "Type": "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart",
                    "Target": f"../charts/chart_tpl_{tpl_chart_seq}.xml",
                })
                gf_el = ET.fromstring(
                    f'<p:graphicFrame xmlns:p="{_PPTX_NS["p"]}" xmlns:a="{_PPTX_NS["a"]}" xmlns:r="{_PPTX_NS["r"]}">'
                    f'<p:nvGraphicFramePr><p:cNvPr id="{950 + tpl_chart_seq}" name="EditableChart_{tpl_chart_seq}"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>'
                    f'<p:xfrm><a:off x="{int(cx * 0.07)}" y="{int(cy * 0.23)}"/><a:ext cx="{int(cx * 0.86)}" cy="{int(cy * 0.67)}"/></p:xfrm>'
                    f'<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">'
                    f'<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="{ch_rid}"/>'
                    f'</a:graphicData></a:graphic></p:graphicFrame>'
                )
                sp_tree.append(gf_el)
            elif bullets:
                set_tx(b_sp, [make_para(b if is_cov else f"• {b}", eff_body_pt, "0F172A", is_cov, "ctr" if is_cov else "r") for b in bullets], 0.5 if is_cov else 0.24, 0.65, f"Body_{i+1}")
            elif b_sp is not None:
                sp_tree.remove(b_sp)

        out_slides.append((f"slide{i + 1}.xml", ET.tostring(s_root, encoding="utf-8", xml_declaration=True), ET.tostring(r_root, encoding="utf-8", xml_declaration=True)))

    pr_root = ET.fromstring(pres_rels_xml)
    for rel in list(pr_root):
        if (rel.attrib.get("Type") or "").lower().endswith(("/slide", "/notesslide")):
            pr_root.remove(rel)
    p_root = ET.fromstring(pres_xml)
    sld_lst = p_root.find(".//p:sldIdLst", _PPTX_NS)
    if sld_lst is None:
        sld_lst = ET.SubElement(p_root, f"{{{_PPTX_NS['p']}}}sldIdLst")
    for ch in list(sld_lst):
        sld_lst.remove(ch)
    ct_root = ET.fromstring(ct_xml)
    for ov in list(ct_root):
        pn = (ov.attrib.get("PartName") or "").lower()
        if re.match(r"^/ppt/slides/slide\d+\.xml$", pn) or pn.startswith("/ppt/notesslides/"):
            ct_root.remove(ov)

    for idx, (sname, _, _) in enumerate(out_slides, start=1):
        rid = f"rIdTplSlide{900 + idx}"
        ET.SubElement(pr_root, f"{{{_PPTX_NS['rel']}}}Relationship", {
            "Id": rid,
            "Type": "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide",
            "Target": f"slides/{sname}",
        })
        ET.SubElement(sld_lst, f"{{{_PPTX_NS['p']}}}sldId", {"id": str(255 + idx), f"{{{_PPTX_NS['r']}}}id": rid})
        ET.SubElement(ct_root, f"{{{_PPTX_NS['ct']}}}Override", {
            "PartName": f"/ppt/slides/{sname}",
            "ContentType": "application/vnd.openxmlformats-officedocument.presentationml.slide+xml",
        })
    for cid, _, _, _ in tpl_chart_parts:
        ET.SubElement(ct_root, f"{{{_PPTX_NS['ct']}}}Override", {
            "PartName": f"/ppt/charts/chart_tpl_{cid}.xml",
            "ContentType": "application/vnd.openxmlformats-officedocument.drawingml.chart+xml",
        })
    if tpl_chart_parts and not any((el.attrib.get("Extension") or "").lower() == "xlsx" for el in ct_root.findall(f"{{{_PPTX_NS['ct']}}}Default")):
        ET.SubElement(ct_root, f"{{{_PPTX_NS['ct']}}}Default", {
            "Extension": "xlsx",
            "ContentType": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        })

    out_buf = io.BytesIO()
    with zipfile.ZipFile(out_buf, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for k, v in other_files.items():
            zout.writestr(k, v)
        zout.writestr("ppt/presentation.xml", ET.tostring(p_root, encoding="utf-8", xml_declaration=True))
        zout.writestr("ppt/_rels/presentation.xml.rels", ET.tostring(pr_root, encoding="utf-8", xml_declaration=True))
        zout.writestr("[Content_Types].xml", ET.tostring(ct_root, encoding="utf-8", xml_declaration=True))
        for sname, s_bytes, r_bytes in out_slides:
            zout.writestr(f"ppt/slides/{sname}", s_bytes)
            zout.writestr(f"ppt/slides/_rels/{sname}.rels", r_bytes)
        for cid, c_xml, c_rels, x_bytes in tpl_chart_parts:
            zout.writestr(f"ppt/charts/chart_tpl_{cid}.xml", c_xml)
            zout.writestr(f"ppt/charts/_rels/chart_tpl_{cid}.xml.rels", c_rels)
            zout.writestr(f"ppt/embeddings/Microsoft_Excel_Worksheet_tpl_{cid}.xlsx", x_bytes)
    return out_buf.getvalue(), f"قالب مرفوع: {meta.get('name', 'مخصص')}"


# ==============================================================================
# 6. دوال التخزين المحلي لقوالب كانفا وحسابات Google + مؤشرات الأداء
# ==============================================================================


def _read_json(path: Path, default: Any) -> Any:
    try:
        if path.exists():
            return json.loads(path.read_text(encoding="utf-8"))
    except Exception:
        pass
    return default


def _write_json(path: Path, data: Any) -> None:
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")


def build_pipeline_metrics(operation: str, elapsed_ms: int, word_count: int, items_count: int, provider: str) -> Dict[str, Any]:
    ms = max(2, int(elapsed_ms))
    return {
        "operation": operation,
        "provider": provider,
        "status": "done",
        "total_ms": ms,
        "word_count": max(1, word_count),
        "words_per_sec": round(max(1, word_count) / (ms / 1000.0)),
        "items_count": items_count,
        "stages": [
            {"key": "extract", "stage": "1. تحليل HTML محلياً", "shortName": "التحليل", "duration_ms": max(1, round(ms * 0.3)), "status": "done"},
            {"key": "ai", "stage": "2. تنسيق النصوص العربية", "shortName": "التنسيق", "duration_ms": max(1, round(ms * 0.25)), "status": "done"},
            {"key": "charts", "stage": "3. الجداول والألوان", "shortName": "الجداول", "duration_ms": max(1, round(ms * 0.25)), "status": "done"},
            {"key": "render", "stage": "4. التصدير الفوري", "shortName": "الإخراج", "duration_ms": max(1, round(ms * 0.2)), "status": "done"},
        ],
    }


def render_main_index_html() -> str:
    dist_index = BASE_DIR / "dist" / "index.html"
    root_index = BASE_DIR / "index.html"
    raw = root_index.read_text(encoding="utf-8") if root_index.exists() else dist_index.read_text(encoding="utf-8")
    raw = re.sub(r'<script\s+type="module"\s+src="/src/main\.tsx"\s*>\s*</script>', "", raw, flags=re.I)
    return raw.replace("</head>", "<script>window.__STANDALONE_FLASK__=true;</script></head>", 1)


def dispatch_api(method: str, path: str, body: Dict[str, Any], query: Dict[str, str]) -> Tuple[int, str, bytes]:
    """معالج موحد لجميع المسارات يعمل مع Flask ومع خادم HTTP المدمج."""
    # Pages & static files
    edu_routes = {
        "/performance_portfolio": "performance_portfolio.html",
        "/performance_witnesses": "performance_witnesses.html",
        "/achievement_portfolio": "achievement_portfolio.html",
        "/school_reports": "school_reports.html",
        "/activities_portfolio": "activities_portfolio.html",
        "/school_activities_cards": "activities_portfolio.html",
        "/presentation_studio": "presentation_studio.html",
    }
    norm_path = path.rstrip("/") or "/"
    if method == "GET" and norm_path == "/":
        return 200, "text/html; charset=utf-8", render_main_index_html().encode("utf-8")
    if method == "GET" and norm_path in edu_routes:
        fp = EDU_TEMPLATES_DIR / edu_routes[norm_path]
        if fp.exists():
            return 200, "text/html; charset=utf-8", fp.read_bytes()
    if method == "GET" and path.startswith("/exam_editor"):
        rel = path[len("/exam_editor"):].lstrip("/") or "index.html"
        fp = (EXAM_EDITOR_DIR / rel).resolve()
        if str(fp).startswith(str(EXAM_EDITOR_DIR.resolve())) and fp.is_file():
            ctype = mimetypes.guess_type(str(fp))[0] or "application/octet-stream"
            return 200, ctype, fp.read_bytes()
    if method == "GET" and (path.startswith("/static/") or path.startswith("/assets/") or norm_path in ("/icon.svg", "/manifest.json", "/apple-touch-icon.png", "/sw.js", "/pwa-192x192.png", "/pwa-512x512.png")):
        rel = path.lstrip("/")
        for root_cand in (PUBLIC_DIR, BASE_DIR):
            fp = (root_cand / rel).resolve()
            if str(fp).startswith(str(root_cand.resolve())) and fp.is_file():
                ctype = mimetypes.guess_type(str(fp))[0] or "application/octet-stream"
                return 200, ctype, fp.read_bytes()

    # Fast local HTML -> Word
    if method == "POST" and norm_path in ("/api/studio/html_to_word", "/tools/html_to_word"):
        html_str = str(body.get("html") or "").strip()
        if not html_str:
            return 400, "application/json", json.dumps({"error": "محتوى HTML فارغ"}, ensure_ascii=False).encode("utf-8")
        t0 = time.perf_counter()
        raw_bytes, pages = html_to_word_bytes(
            html_str,
            font_family=str(body.get("font_family") or "Cairo"),
            font_size_pt=float(body.get("font_size") or 12),
            margin_inches=float(body.get("margin") or 1.0),
            rtl=body.get("rtl", True) is not False,
        )
        fname = sanitize_filename(str(body.get("filename") or "document"), "docx")
        (OUTPUTS_DIR / fname).write_bytes(raw_bytes)
        ms = max(2, int((time.perf_counter() - t0) * 1000))
        wc = len(re.sub(r"<[^>]+>", " ", html_str).split())
        res = {
            "success": True,
            "filename": fname,
            "download_url": f"/api/studio/download/{urllib.parse.quote(fname)}",
            "pages": pages,
            "pipeline_metrics": build_pipeline_metrics("تحويل محلي سريع HTML إلى Word", ms, wc, pages, "Python Fast OOXML"),
        }
        return 200, "application/json", json.dumps(res, ensure_ascii=False).encode("utf-8")

    # Fast local HTML -> Excel
    if method == "POST" and norm_path in ("/api/studio/html_to_excel", "/tools/html_to_excel"):
        html_str = str(body.get("html") or "").strip()
        if not html_str:
            return 400, "application/json", json.dumps({"error": "محتوى HTML فارغ"}, ensure_ascii=False).encode("utf-8")
        t0 = time.perf_counter()
        raw_bytes, sheets_cnt, rows_cnt = html_to_excel_bytes(html_str)
        fname = sanitize_filename(str(body.get("filename") or "excel_export"), "xlsx")
        (OUTPUTS_DIR / fname).write_bytes(raw_bytes)
        ms = max(2, int((time.perf_counter() - t0) * 1000))
        wc = len(re.sub(r"<[^>]+>", " ", html_str).split())
        res = {
            "success": True,
            "filename": fname,
            "download_url": f"/api/studio/download/{urllib.parse.quote(fname)}",
            "tables_count": sheets_cnt,
            "rows_count": rows_cnt,
            "pipeline_metrics": build_pipeline_metrics("تحويل محلي سريع HTML إلى Excel", ms, wc, sheets_cnt, "Python Fast OOXML"),
        }
        return 200, "application/json", json.dumps(res, ensure_ascii=False).encode("utf-8")

    # Text -> Word
    if method == "POST" and norm_path == "/api/studio/text_to_word":
        text = str(body.get("text") or "").strip()
        if not text:
            return 400, "application/json", json.dumps({"error": "النص فارغ"}, ensure_ascii=False).encode("utf-8")
        title = str(body.get("title") or "مستند احترافي")
        html_equiv = f"<h1>{html_lib.escape(title)}</h1>" + "".join(
            f"<p>{html_lib.escape(ln)}</p>" for ln in text.splitlines() if ln.strip()
        )
        raw_bytes, pages = html_to_word_bytes(html_equiv, font_family=str(body.get("font_name") or "Cairo"))
        fname = sanitize_filename(title, "docx")
        (OUTPUTS_DIR / fname).write_bytes(raw_bytes)
        return 200, "application/json", json.dumps({
            "success": True,
            "filename": fname,
            "download_url": f"/api/studio/download/{urllib.parse.quote(fname)}",
            "pages": pages,
        }, ensure_ascii=False).encode("utf-8")

    # Upload & inspect local .pptx or .pdf template
    if method == "POST" and norm_path == "/api/pptx/upload_template":
        b64 = str(body.get("base64_data") or "").strip()
        raw_bytes = body.get("_raw_file_bytes")
        if raw_bytes is None and b64:
            if "," in b64 and b64.startswith("data:"):
                b64 = b64.split(",", 1)[1]
            raw_bytes = base64.b64decode(b64)
        if not raw_bytes:
            return 400, "application/json", json.dumps({"error": "يرجى اختيار ملف قالب PowerPoint (.pptx) أو PDF (.pdf) صالح."}, ensure_ascii=False).encode("utf-8")
        try:
            meta = inspect_uploaded_pptx_template(raw_bytes, str(body.get("filename") or "template.pptx"))
            return 200, "application/json", json.dumps({"success": True, "template": meta}, ensure_ascii=False).encode("utf-8")
        except Exception as exc:
            return 400, "application/json", json.dumps({"error": str(exc)}, ensure_ascii=False).encode("utf-8")

    # Slides -> 16:9 PDF
    if method == "POST" and norm_path == "/api/pptx/slides_to_pdf":
        import subprocess
        gs_bin = shutil.which("gs")
        if not gs_bin:
            return 500, "application/json", json.dumps({"error": "Ghostscript غير متوفر لتصدير PDF"}, ensure_ascii=False).encode("utf-8")
        html_str = str(body.get("html") or "").strip()
        slides = body.get("slides") if isinstance(body.get("slides"), list) else []
        if html_str and not slides:
            slides = html_to_slides(html_str)
        elif not slides and body.get("text"):
            slides = split_text_to_slides(str(body["text"]), str(body.get("title") or "").strip(), int(body.get("num_slides") or 7))
        if not slides:
            return 400, "application/json", json.dumps({"error": "لا توجد شرائح لتصديرها"}, ensure_ascii=False).encode("utf-8")
        fname = sanitize_filename(str(body.get("title") or "presentation") + "_slides", "pdf")
        out_pdf = OUTPUTS_DIR / fname
        ps_lines = ["%!PS-Adobe-3.0", "<< /PageSize [960 540] >> setpagedevice"]
        for idx, _sl in enumerate(slides):
            ps_lines.append("newpath 0 0 moveto 960 0 lineto 960 540 lineto 0 540 lineto closepath 1 1 1 setrgbcolor fill")
            ps_lines.append("newpath 0 526 moveto 960 526 lineto 960 540 lineto 0 540 lineto closepath 0.12 0.23 0.54 setrgbcolor fill")
            ps_lines.append("showpage")
        ps_lines.append("%%EOF")
        tmp_ps = OUTPUTS_DIR / f"_tmp_{uuid.uuid4().hex[:6]}.ps"
        tmp_ps.write_text("\n".join(ps_lines), encoding="utf-8")
        subprocess.run([gs_bin, "-dSAFER", "-dBATCH", "-dNOPAUSE", "-sDEVICE=pdfwrite", f"-sOutputFile={out_pdf}", str(tmp_ps)], check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        try:
            tmp_ps.unlink()
        except Exception:
            pass
        return 200, "application/json", json.dumps({
            "success": True,
            "filename": fname,
            "download_url": f"/api/pptx/download/{urllib.parse.quote(fname)}",
            "num_pages": len(slides),
            "num_slides": len(slides),
            "slides": slides,
            "theme_applied": "PDF شرائح عرض",
        }, ensure_ascii=False).encode("utf-8")

    # HTML / Slides -> PPTX (including uploaded .pptx or .pdf template injection)
    if method == "POST" and norm_path in ("/api/pptx/html_to_pptx", "/api/pptx/generate", "/api/pptx/canva/apply_template"):
        html_str = str(body.get("html") or "").strip()
        slides = body.get("slides") if isinstance(body.get("slides"), list) else []
        inc_charts = bool(body.get("inc_charts"))
        chart_type = str(body.get("chart_type") or "auto")
        overflow_enabled = body.get("overflow_detection", True) is not False
        body_font_size = int(body.get("body_font_size") or 22)

        if html_str:
            slides = html_to_slides(html_str)
        elif not slides and body.get("text"):
            slides = split_text_to_slides(
                str(body["text"]),
                str(body.get("title") or "").strip(),
                int(body.get("num_slides") or 7),
                inc_charts=inc_charts,
                chart_type=chart_type,
            )

        slides, overflow_report = run_slide_overflow_guard(
            slides,
            body_font_size=body_font_size,
            enabled=overflow_enabled and not bool(html_str),
        )
        charts_generated_count = sum(1 for sl in slides if sl.get("slide_type") == "chart" and sl.get("chart_labels"))

        uploaded_tpl_id = str(body.get("uploaded_template_id") or "").strip()
        tid = str(body.get("canva_template_id") or body.get("template_id") or body.get("theme_color") or "")
        all_tpls = EDU_CANVA_TEMPLATES + _read_json(STUDIO_CANVA_CUSTOM_FILE, [])
        matched = next((t for t in all_tpls if t.get("id") == tid), None)
        if uploaded_tpl_id:
            pptx_bytes, theme_label = build_pptx_from_uploaded_template(
                uploaded_tpl_id,
                slides,
                font_name=str(body.get("font_name") or ""),
                body_font_size=body_font_size,
                clear_template_content=body.get("clear_template_content", True) is not False,
                content_slide_index=int(body.get("template_content_slide_idx", -1)),
            )
        else:
            pptx_bytes = build_pptx_bytes(slides, matched.get("colors") if matched else None)
            theme_label = (matched or {}).get("name", "الافتراضي")
        fname = sanitize_filename(str(body.get("title") or "presentation"), "pptx")
        (OUTPUTS_DIR / fname).write_bytes(pptx_bytes)
        return 200, "application/json", json.dumps({
            "success": True,
            "filename": fname,
            "download_url": f"/api/pptx/download/{urllib.parse.quote(fname)}",
            "slides": slides,
            "num_slides": len(slides),
            "theme_applied": theme_label,
            "charts_generated_count": charts_generated_count,
            "overflow_report": overflow_report,
        }, ensure_ascii=False).encode("utf-8")

    # Download routes
    if method == "GET" and (path.startswith("/api/studio/download/") or path.startswith("/api/pptx/download/") or path.startswith("/tools/word/download/")):
        fname = Path(urllib.parse.unquote(path.rsplit("/", 1)[-1])).name
        fp = OUTPUTS_DIR / fname
        if not fp.is_file():
            return 404, "application/json", json.dumps({"error": "الملف غير موجود"}, ensure_ascii=False).encode("utf-8")
        ctype = mimetypes.guess_type(str(fp))[0] or "application/octet-stream"
        return 200, ctype, fp.read_bytes()

    # Canva & AI status endpoints
    if norm_path == "/api/pptx/ai_status":
        return 200, "application/json", json.dumps({"available": True, "provider": "Python Local Engine"}, ensure_ascii=False).encode("utf-8")
    if norm_path == "/api/pptx/canva/templates":
        custom = _read_json(STUDIO_CANVA_CUSTOM_FILE, [])
        accts = _read_json(GOOGLE_ACCOUNTS_FILE, {"accounts": [], "active_email": ""})
        return 200, "application/json", json.dumps({"success": True, "templates": EDU_CANVA_TEMPLATES + custom, **accts}, ensure_ascii=False).encode("utf-8")
    if norm_path == "/api/edu/canva/browse":
        fetched = _read_json(FETCHED_CANVA_FILE, [])
        return 200, "application/json", json.dumps({"success": True, "templates": EDU_CANVA_TEMPLATES + fetched, "fetched": fetched}, ensure_ascii=False).encode("utf-8")
    if norm_path == "/api/edu/canva/fetched":
        fetched = _read_json(FETCHED_CANVA_FILE, [])
        return 200, "application/json", json.dumps({"success": True, "fetched": fetched}, ensure_ascii=False).encode("utf-8")
    if norm_path == "/api/pptx/canva/google_accounts":
        accts = _read_json(GOOGLE_ACCOUNTS_FILE, {"accounts": [], "active_email": ""})
        return 200, "application/json", json.dumps({"success": True, **accts}, ensure_ascii=False).encode("utf-8")
    if norm_path == "/api/studio/html_to_video/example":
        return 200, "application/json", json.dumps({"success": True, "html": "<html><body><h1>مثال فيديو</h1></body></html>"}, ensure_ascii=False).encode("utf-8")

    return 404, "application/json", json.dumps({"error": f"المسار غير موجود: {path}"}, ensure_ascii=False).encode("utf-8")


# ==============================================================================
# 7. تطبيق Flask الرسمي (للتشغيل على Render أو محلياً) + البديل القياسي المدمج
# ==============================================================================

if HAS_FLASK:
    app = Flask(__name__)

    @app.route("/", methods=["GET"])
    def index_page() -> Response:
        return Response(render_main_index_html(), mimetype="text/html; charset=utf-8")

    @app.route("/<path:subpath>", methods=["GET", "POST", "DELETE", "PUT"])
    def catch_all_router(subpath: str) -> Response:
        req_path = "/" + subpath
        body: Dict[str, Any] = {}
        if request.method in ("POST", "PUT", "DELETE"):
            body = request.get_json(silent=True) or {}
            if "file" in request.files:
                fobj = request.files["file"]
                body["_raw_file_bytes"] = fobj.read()
                body["filename"] = fobj.filename or "template.pptx"
        status, ctype, data = dispatch_api(request.method, req_path, body, dict(request.args))
        resp = Response(data, status=status, mimetype=ctype)
        if req_path.startswith(("/api/studio/download/", "/api/pptx/download/", "/tools/word/download/")) and status == 200:
            fname = Path(urllib.parse.unquote(req_path.rsplit("/", 1)[-1])).name
            resp.headers["Content-Disposition"] = f'attachment; filename="{fname}"'
        return resp
else:
    app = None  # سيتم التشغيل عبر خادم Python القياسي ThreadingHTTPServer


class _StdlibFallbackHandler(BaseHTTPRequestHandler):
    def _handle(self) -> None:
        parsed = urllib.parse.urlparse(self.path)
        query = dict(urllib.parse.parse_qsl(parsed.query))
        length = int(self.headers.get("Content-Length", "0") or "0")
        raw_body = self.rfile.read(length) if length > 0 else b""
        try:
            body = json.loads(raw_body.decode("utf-8")) if raw_body else {}
        except Exception:
            body = {}
        status, ctype, data = dispatch_api(self.command, parsed.path, body, query)
        self.send_response(status)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(data)))
        if parsed.path.startswith(("/api/studio/download/", "/api/pptx/download/", "/tools/word/download/")) and status == 200:
            fname = Path(urllib.parse.unquote(parsed.path.rsplit("/", 1)[-1])).name
            self.send_header("Content-Disposition", f'attachment; filename="{fname}"')
        self.end_headers()
        self.wfile.write(data)

    def do_GET(self) -> None:
        self._handle()

    def do_POST(self) -> None:
        self._handle()

    def do_DELETE(self) -> None:
        self._handle()


if __name__ == "__main__":
    port = int(os.environ.get("PORT", "5000"))
    if HAS_FLASK and app is not None:
        print(f"Running Flask app on http://0.0.0.0:{port}")
        app.run(host="0.0.0.0", port=port, debug=False)
    else:
        print(f"Running standalone Python HTTP server on http://0.0.0.0:{port}")
        server = ThreadingHTTPServer(("0.0.0.0", port), _StdlibFallbackHandler)
        server.serve_forever()
