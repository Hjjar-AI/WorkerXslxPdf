#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Generate ONE interactive PDF with a profile page per worker from an Excel file.

Usage:
    python make_profiles.py workers.xlsx
    python make_profiles.py workers.xlsx -o profiles.pdf
    python make_profiles.py workers.xlsx --sheet "حالي" --font C:/Windows/Fonts/arial.ttf

Features:
  * Index page(s) at the start listing every worker (click a name -> jumps to the profile)
  * Every profile page has a "back to index" link
  * PDF bookmarks/outline panel (one entry per worker)
  * Arabic (RTL) text with correct shaping
  * Reads the headers from row 1 automatically: if you add/rename columns,
    they still appear in the profile (under "other data") with no code change.

Install once:
    pip install fpdf2 openpyxl uharfbuzz
"""
import argparse
import datetime as dt
import os
import sys
from pathlib import Path

import openpyxl
from fpdf import FPDF
from fpdf.enums import XPos, YPos

from css_style import Style
import data_tools as D

# --------------------------------------------------------------------------
# 1) Profile layout: section title -> list of column headers (exact Excel text)
#    Headers not listed here are put automatically in the last section.
# --------------------------------------------------------------------------
SECTIONS = [
    ("البيانات الشخصية", [
        "الاسم الاول", "اسم الاب", "الكنية", "اسم ونسبة الام", "الجنس",
        "تاريخ الولادة", "مكان الولادة", "الرقم الوطني", "الجنسية",
        "زمرة الدم", "النفوس", "القيد", "الخانه",
    ]),
    ("بيانات الاتصال والسكن", [
        "الموبايل", "موبايل بديل", "هاتف المنزل", "هاتف عمل", "السكن الحالي",
    ]),
    ("الوضع الوظيفي", [
        "الفئة", "رقم شام كاش", "العمل المسند إليه (المسمى الوظيفي الحالي)",
        "مكان العمل (القسم )", "حالة العامل الوظيفية", "مثبت / عقد",
        "نوع التعين", "قانون التعيين", "خاضع للزيادة النوعية", "النقاط",
        "الاجازات", "النقابة", "عدد المباشرات", "الفرز", "السجل", "البصمة",
    ]),
    ("جهة العمل", [
        "الجهة(الوزارة) التابع لها", "المديرية التي يتبع لها",
        "محافظة العمل", "مكان العمل",
    ]),
    ("تواريخ وقرارات التعيين", [
        "رقم قرار التعيين", "تاريخ قرار التعيين( العقد أو التثبيت)",
        "رقم أول عقد", "تاريخ أول عقد (أو قبل التثبيت)",
        "تاريخ المباشرة بالمديرية", "تاريخ المباشرة بمشفى ابن رشد",
        "تاريخ آخر مباشرة بمشفى ابن رشد (في حال تعددها)",
    ]),
    ("المؤهلات العلمية", [
        "آخر مؤهل علمي تم تعيينه على أساسه", "الشهادة حسب التعيين",
        "عام التخرج", "شهادة الاختصاص",
    ]),
    ("الوضع العائلي", [
        "الوضع العائلي", "عدد الأولاد", "عمل الزوج", "عمل الأب",
        "عدد الأخوة", "عدد الأخوات",
    ]),
    ("الإعاقة", ["وجود اعاقة", "نوع الاعاقة"]),
    ("ملاحظات", ["ملاحظات"]),
]
OTHER_TITLE = "بيانات أخرى"
LONG_FIELDS = {"ملاحظات"}          # shown full width
NAME_COL = "الاسم الثلاثي"
SUBTITLE_COLS = ["العمل المسند إليه (المسمى الوظيفي الحالي)", "مكان العمل (القسم )"]
INDEX_EXTRA_COLS = ["العمل المسند إليه (المسمى الوظيفي الحالي)", "مكان العمل (القسم )"]
ID_COLS = ["الرقم الوطني"]          # always keep as text (no 1.2E+10 etc.)

# folder of the program: next to the .py files, or next to the .exe when bundled with PyInstaller
APP_DIR = (Path(sys.executable).resolve().parent if getattr(sys, "frozen", False)
           else Path(__file__).resolve().parent)

# design comes from style.css (see css_style.py); ST is loaded in run()
ST = Style.load()

FONT_CANDIDATES = [
    # (regular, bold)
    ("C:/Windows/Fonts/arial.ttf", "C:/Windows/Fonts/arialbd.ttf"),
    ("C:/Windows/Fonts/tahoma.ttf", "C:/Windows/Fonts/tahomabd.ttf"),
    ("C:/Windows/Fonts/segoeui.ttf", "C:/Windows/Fonts/segoeuib.ttf"),
    ("/Library/Fonts/Arial Unicode.ttf", None),
    ("/System/Library/Fonts/Supplemental/Arial.ttf",
     "/System/Library/Fonts/Supplemental/Arial Bold.ttf"),
    ("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
     "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"),
    ("/usr/share/fonts/dejavu/DejaVuSans.ttf",
     "/usr/share/fonts/dejavu/DejaVuSans-Bold.ttf"),
    ("/usr/share/fonts/TTF/DejaVuSans.ttf", "/usr/share/fonts/TTF/DejaVuSans-Bold.ttf"),
]


def named_font(name):
    """'tajawal' / 'arial' / 'tahoma' / 'segoe ui' -> (regular, bold) paths, or None if not installed"""
    name = (name or "").strip().strip('"\'').lower()
    if name == "tajawal":                                   # bundled in the fonts folder
        reg, bold = APP_DIR / "fonts" / "Tajawal-Regular.ttf", APP_DIR / "fonts" / "Tajawal-Bold.ttf"
        if reg.exists():
            return str(reg), str(bold if bold.exists() else reg)
        return None
    keys = {"arial": ("arial.ttf", "arialbd.ttf", "Arial.ttf", "Arial Bold.ttf"),
            "tahoma": ("tahoma.ttf", "tahomabd.ttf"),
            "segoe ui": ("segoeui.ttf", "segoeuib.ttf"),
            "dejavu sans": ("DejaVuSans.ttf", "DejaVuSans-Bold.ttf")}.get(name)
    if not keys:
        return None
    dirs = ["C:/Windows/Fonts", "/Library/Fonts", "/System/Library/Fonts/Supplemental",
            "/usr/share/fonts/truetype/dejavu", "/usr/share/fonts/dejavu", "/usr/share/fonts/TTF"]
    for d in dirs:
        reg = Path(d) / keys[0]
        if not reg.exists() and len(keys) > 2:
            reg = Path(d) / keys[2]
        if reg.exists():
            bold = Path(d) / (keys[1] if reg.name == keys[0] else keys[3])
            return str(reg), str(bold if bold.exists() else reg)
    return None


def find_fonts(user_font=None, user_bold=None):
    """user_font: a .ttf path or a name (Tajawal, Arial, Tahoma, Segoe UI) or empty = automatic"""
    if user_font:
        if os.path.exists(user_font):
            return user_font, user_bold if user_bold and os.path.exists(user_bold) else user_font
        found = named_font(user_font)
        if found:
            return found
        print(f"تنبيه: الخط «{user_font}» غير موجود، سيتم اختيار خط تلقائي", file=sys.stderr)
    for f in sorted(APP_DIR.glob("*.ttf")):              # a font placed next to the program wins
        return str(f), str(f)
    for name in ("tajawal", "arial", "tahoma", "segoe ui", "dejavu sans"):
        found = named_font(name)
        if found:
            return found
    for reg, bold in FONT_CANDIDATES:
        if os.path.exists(reg):
            return reg, bold if bold and os.path.exists(bold) else reg
    sys.exit("لم يتم العثور على خط يدعم العربية. مرّر خطاً عبر --font مسار_الخط.ttf")


# --------------------------------------------------------------------------
# 2) Excel reading
# --------------------------------------------------------------------------
def known_headers(cfg=None):
    """canonical header names the program knows (used to match spelling variants)"""
    cfg = cfg or {}
    known = []
    for _, cols in SECTIONS:
        known += cols
    known += [NAME_COL] + list(SUBTITLE_COLS) + list(DEFAULT_HIDDEN)
    for g in cfg.get("groups") or []:
        known += g.get("fields", [])
    known += list(cfg.get("hidden") or [])
    known += list((cfg.get("aliases") or {}).values())
    return list(dict.fromkeys(known))


def load_data(excel, cfg):
    return D.load_table(excel, cfg.get("sheet") or None, int(cfg.get("header_row") or 0),
                        known_headers(cfg), cfg.get("aliases"), cfg.get("fuzzy_headers", True))


def worker_name(rec):
    name = rec.get(NAME_COL, "")
    if not name:
        name = " ".join(x for x in (rec.get("الاسم الاول", ""),
                                    rec.get("اسم الاب", ""),
                                    rec.get("الكنية", "")) if x)
    return name or f"(بدون اسم - صف {rec['_row']})"


# --------------------------------------------------------------------------
# 3) PDF
# --------------------------------------------------------------------------
def fill_rect(pdf, color, x, y, w, h):
    if color:
        pdf.set_fill_color(*color)
        pdf.rect(x, y, w, h, style="F")


class ProfilePDF(FPDF):
    def __init__(self, font, bold, title):
        super().__init__(format="A4")
        self.add_font("ar", "", font)
        self.add_font("ar", "B", bold)
        self.set_text_shaping(True, direction="rtl", script="arab", language="ara")
        self.set_auto_page_break(False)
        top, right, bottom, left = ST.margin("@page")
        self.set_margins(left, top, right)
        self.bottom_mm = bottom
        self.set_title(title)
        self.set_creator("make_profiles.py")
        self.index_link = None                         # set later (page 1)
        self.current_worker = None

    # footer (page number) on every page
    def footer(self):
        self.set_y(-max(4.5, self.bottom_mm * 0.65))
        self.set_font("ar", "", ST.pt(".footer", "font-size", 8))
        self.set_text_color(*(ST.color(".footer", "color", (110, 110, 110)) or (110, 110, 110)))
        self.cell(0, 5, f"{self.page_no()}", align="C")

    def hline(self, y=None, color=(200, 210, 220)):
        y = y if y is not None else self.get_y()
        self.set_draw_color(*color)
        self.line(self.l_margin, y, self.w - self.r_margin, y)


def back_to_index_button(pdf, link, header_h):
    size = ST.pt(".back-button", "font-size", 9.5)
    text = ST.text(".back-button", "content", "العودة إلى الفهرس")
    pdf.set_font("ar", "B", size)
    w = max(30, pdf.get_string_width(text) + 8)
    h = max(5.5, size * 0.68)
    pdf.set_xy(pdf.l_margin, max(0.5, (header_h - h) / 2))
    bg = ST.color(".back-button", "background", (255, 255, 255))
    if bg:
        pdf.set_fill_color(*bg)
    pdf.set_text_color(*(ST.color(".back-button", "color", (31, 78, 121)) or (31, 78, 121)))
    pdf.cell(w, h, text, align="C", fill=bool(bg), link=link, border=0)
    return w


def profile_header(pdf, name, subtitle, number, cont=False):
    hh = ST.mm(".header", "height", 13.5)
    fill_rect(pdf, ST.color(".header", "background", (31, 78, 121)), 0, 0, pdf.w, hh)
    bw = back_to_index_button(pdf, pdf.index_link, hh)
    x = pdf.l_margin + bw + 4
    wdt = pdf.w - pdf.r_margin - x
    name_size = ST.pt(".header", "font-size", 16)
    sub_size = ST.pt(".header .subtitle", "font-size", 9.5)
    name_h, sub_h = name_size * 0.45, sub_size * 0.5
    y0 = max(0.4, (hh - name_h - (sub_h if subtitle else 0)) / 2)
    pdf.set_text_color(*(ST.color(".header", "color", (255, 255, 255)) or (255, 255, 255)))
    pdf.set_font("ar", "B", name_size)
    pdf.set_xy(x, y0)
    pdf.cell(wdt, name_h, f"{number}. " + name + ("  (تابع)" if cont else ""), align="R")
    if subtitle:
        pdf.set_text_color(*(ST.color(".header .subtitle", "color", (255, 255, 255)) or (255, 255, 255)))
        pdf.set_font("ar", "", sub_size)
        pdf.set_xy(x, y0 + name_h)
        pdf.cell(wdt, sub_h, subtitle, align="R")
    pdf.set_y(hh + 3)


def tint(color, k=0.88):
    """mix a colour with white (k = amount of white)"""
    return tuple(int(c + (255 - c) * k) for c in color)


def section_title(pdf, title, color=None):
    h = ST.mm(".section-title", "height", 8.5) * SCALE
    if color:
        bg, fg = tint(color), color
    else:
        bg = ST.color(".section-title", "background", (234, 241, 248))
        fg = ST.color(".section-title", "color", (31, 78, 121)) or (31, 78, 121)
    if bg:
        pdf.set_fill_color(*bg)
    pdf.set_text_color(*fg)
    pdf.set_font("ar", "B", ST.pt(".section-title", "font-size", 16) * SCALE)
    pdf.set_x(pdf.l_margin)
    pdf.cell(pdf.w - 2 * pdf.l_margin, h, "  " + title + "  ", align="R", fill=bool(bg),
             new_x=XPos.LMARGIN, new_y=YPos.NEXT)
    pdf.ln(0.8)


def empty_text():
    return ST.text(".value.empty", "content", "—")


def label_fit(pdf, label, width):
    """Largest label font size (<= label size) that fits in at most 2 lines."""
    size = LABEL_SIZE
    while True:
        pdf.set_font("ar", "", size)
        n = len(pdf.multi_cell(width, LABEL_H, label, dry_run=True,
                               output="LINES", align="R"))
        if n <= 2 or size <= 8:
            return size, max(1, min(n, 2)) if size > 8 else max(1, n)
        size -= 0.5


def label_lines(pdf, label, width):
    return label_fit(pdf, label, width)[1]


def field_height(pdf, text, width, label=""):
    ll = label_lines(pdf, label, width) if label else 1
    pdf.set_font("ar", "", VAL_SIZE)
    lines = pdf.multi_cell(width, LINE_H, text or empty_text(), dry_run=True,
                           output="LINES", align="R")
    return LABEL_H * ll + LINE_H * max(1, len(lines)) + 2.0 * SCALE


def draw_field(pdf, x, y, width, label, text, height):
    pdf.set_xy(x, y)
    size, ll = label_fit(pdf, label, width)
    pdf.set_font("ar", "", size)
    pdf.set_text_color(*(ST.color(".label", "color", (110, 110, 110)) or (110, 110, 110)))
    pdf.multi_cell(width, LABEL_H, label, align="R")
    pdf.set_xy(x, y + LABEL_H * ll)
    pdf.set_font("ar", "", VAL_SIZE)
    if text:
        pdf.set_text_color(*(ST.color(".value", "color", (0, 0, 0)) or (0, 0, 0)))
    else:
        pdf.set_text_color(*(ST.color(".value.empty", "color", (170, 170, 170)) or (170, 170, 170)))
    pdf.multi_cell(width, LINE_H, text or empty_text(), align="R")
    lc = ST.color(".field", "border-color", (200, 210, 220))
    if lc:
        pdf.set_draw_color(*lc)
        pdf.line(x, y + height - 0.8, x + width, y + height - 0.8)


def build_sections(headers):
    used = set()
    result = []
    for title, cols in SECTIONS:
        present = [c for c in cols if c in headers]
        used.update(present)
        if present:
            result.append((title, present))
    rest = [h for h in headers if h not in used and h != NAME_COL
            and h not in ("مدقق", "تسلسل مخصص")]
    if rest:
        result.append((OTHER_TITLE, rest))
    return result


def geom(pdf, ncol):
    gap = ST.mm(".profile", "column-gap", 3)
    colw = (pdf.w - 2 * pdf.l_margin - gap * (ncol - 1)) / ncol
    xs = [pdf.w - pdf.r_margin - colw - k * (colw + gap) for k in range(ncol)]  # right -> left
    return colw, xs


def group_columns(title):
    n = (GROUP_OPTS.get(title) or {}).get("columns")
    try:
        n = int(n)
    except (TypeError, ValueError):
        n = 0
    return max(1, min(6, n)) if n else NCOL


def group_color(title):
    c = (GROUP_OPTS.get(title) or {}).get("color")
    if not c:
        return None
    parsed = Style._parse_color(str(c))
    return parsed or None


def iter_rows(items, ncol):
    """yield (is_long, [(label, text), ...]) following the same rules for measuring and drawing"""
    i = 0
    while i < len(items):
        if items[i][0] in LONG_FIELDS:
            yield True, [items[i]]
            i += 1
            continue
        group = []
        while i < len(items) and len(group) < ncol and items[i][0] not in LONG_FIELDS:
            group.append(items[i])
            i += 1
        yield False, group


def visible_items(rec, cols):
    return [(c, rec.get(c, "")) for c in cols if rec.get(c, "") or not HIDE_EMPTY]


def disp(label):
    return LABELS.get(label) or label


def missing_note(pdf, rec):
    """(text, height) of the 'required fields missing' line, or ('', 0)"""
    miss = rec.get("_missing") if SHOW_COMPLETE else None
    if not miss:
        return "", 0.0
    text = ST.text(".missing", "content", "حقول مطلوبة ناقصة:") + " " + "، ".join(disp(m) for m in miss)
    pdf.set_font("ar", "", ST.pt(".missing", "font-size", 10))
    lines = pdf.multi_cell(pdf.w - 2 * pdf.l_margin, 5, text, dry_run=True, output="LINES", align="R")
    return text, 5.0 * max(1, len(lines)) + 1.5


def measure_worker(pdf, rec, sections, note_h):
    """height of a whole profile at the current scale (used by one-page mode)"""
    total = ST.mm(".header", "height", 13.5) + 3 + note_h
    full = pdf.w - 2 * pdf.l_margin
    for title, cols in sections:
        items = visible_items(rec, cols)
        if not items:
            continue
        ncol = group_columns(title)
        colw, _ = geom(pdf, ncol)
        total += ST.mm(".section-title", "height", 8.5) * SCALE + 0.8
        for is_long, grp in iter_rows(items, ncol):
            w = full if is_long else colw
            total += max(field_height(pdf, t, w, disp(lab)) for lab, t in grp)
        total += ST.mm(".profile", "section-gap", 1.5) * SCALE
    return total


def render_worker(pdf, rec, number, sections, headers):
    name = worker_name(rec)
    subtitle = " - ".join(x for x in (rec.get(c, "") for c in SUBTITLE_COLS) if x)
    if SHOW_COMPLETE and rec.get("_pct") is not None:
        subtitle = (subtitle + "   |   " if subtitle else "") + f"اكتمال الحقول المطلوبة {rec['_pct']}%"

    if number > 1 or getattr(pdf, "summary_used", False):   # worker 1 may use the page after the index
        pdf.add_page()
    pdf.start_section(name, level=0)                   # bookmark + index entry
    pdf.current_worker = (number, name, subtitle)
    rec["_page"] = pdf.page_no()

    note, note_h = missing_note(pdf, rec)
    if ONE_PAGE:                                       # shrink until the profile fits one page
        avail = pdf.h - pdf.bottom_mm - 1.0
        for sc in [1.0 - 0.05 * k for k in range(0, 12)]:
            set_scale(sc)
            if measure_worker(pdf, rec, sections, note_h) <= avail:
                break
    try:
        profile_header(pdf, name, subtitle, number)
        if note:
            pdf.set_text_color(*(ST.color(".missing", "color", (176, 0, 32)) or (176, 0, 32)))
            pdf.set_font("ar", "", ST.pt(".missing", "font-size", 10))
            pdf.set_x(pdf.l_margin)
            pdf.multi_cell(pdf.w - 2 * pdf.l_margin, 5, note, align="R")
            pdf.set_y(pdf.get_y() + 1.5)

        full = pdf.w - 2 * pdf.l_margin
        bottom = pdf.h - pdf.bottom_mm

        def ensure(space):
            if pdf.get_y() + space > bottom:
                pdf.add_page()
                profile_header(pdf, name, subtitle, number, cont=True)

        for title, cols in sections:
            items = visible_items(rec, cols)
            if not items:
                continue
            ncol = group_columns(title)
            colw, xs = geom(pdf, ncol)
            first = []                                 # exact height of the first row of this section
            for is_long, grp in iter_rows(items, ncol):
                w = full if is_long else colw
                first = [field_height(pdf, t, w, disp(lab)) for lab, t in grp]
                break
            ensure(ST.mm(".section-title", "height", 8.5) * SCALE + 0.8 + max(first))
            section_title(pdf, title, group_color(title))
            for is_long, grp in iter_rows(items, ncol):
                w = full if is_long else colw
                h = max(field_height(pdf, t, w, disp(lab)) for lab, t in grp)
                ensure(h)
                y = pdf.get_y()
                for k, (lab, txt) in enumerate(grp):
                    draw_field(pdf, pdf.l_margin if is_long else xs[k], y, w, disp(lab), txt, h)
                pdf.set_y(y + h)
            pdf.ln(ST.mm(".profile", "section-gap", 1.5) * SCALE)
    finally:
        set_scale(1.0)


def select_fields(sections, headers, wanted):
    """Keep only the requested headers, inside the same groups (empty groups vanish)."""
    keep = set()
    for token in wanted:
        token = token.strip()
        if not token:
            continue
        if token in headers:
            keep.add(token)
            continue
        hits = [h for h in headers if token in h]       # partial match
        if not hits:
            print(f"تنبيه: العنوان غير موجود: {token}", file=sys.stderr)
        else:
            if len(hits) > 1:
                print(f"تنبيه: '{token}' يطابق عدة عناوين، تم اختيارها كلها: {', '.join(hits)}",
                      file=sys.stderr)
            keep.update(hits)
    out = []
    for title, cols in sections:
        cols = [c for c in cols if c in keep]
        if cols:
            out.append((title, cols))
    return out


IDX_COLS, IDX_ROW_H = 3, 11.0


def index_geometry(pdf_h):
    """(first_top, other_top, bottom) in mm for the index pages"""
    top, _, bottom, _ = ST.margin("@page")
    title_h = ST.pt(".index-title", "font-size", 24) * 0.54
    sub_h = ST.pt(".index-subtitle", "font-size", 11) * 0.64
    return top + title_h + sub_h + 8, top, pdf_h - bottom


def index_capacity(pdf_h):
    ft, ot, bot = index_geometry(pdf_h)
    return (int((bot - ft) // IDX_ROW_H) * IDX_COLS,
            int((bot - ot) // IDX_ROW_H) * IDX_COLS)


def index_pages_needed(n, pdf_h=297):
    first, other = index_capacity(pdf_h)
    if n <= first:
        return 1
    return 1 + -(-(n - first) // other)


def fit_cell(pdf, w, h, text, style, size, min_size, align, link=None):
    pdf.set_font("ar", style, size)
    while size > min_size and pdf.get_string_width(text) > w - 1:
        size -= 0.5
        pdf.set_font("ar", style, size)
    pdf.cell(w, h, text, align=align, link=link)


def _c(sel, prop, default):
    return ST.color(sel, prop, default) or default


def render_index(pdf, outline):
    """Called by fpdf2 to draw the index pages (columns from CSS, right to left)."""
    t_size = ST.pt(".index-title", "font-size", 24)
    s_size = ST.pt(".index-subtitle", "font-size", 11)
    pdf.set_text_color(*_c(".index-title", "color", (31, 78, 121)))
    pdf.set_font("ar", "B", t_size)
    pdf.set_xy(pdf.l_margin, pdf.get_y())
    pdf.cell(pdf.w - 2 * pdf.l_margin, t_size * 0.54,
             ST.text(".index-title", "content", "فهرس العاملين"), align="R",
             new_x=XPos.LMARGIN, new_y=YPos.NEXT)
    pdf.set_font("ar", "", s_size)
    pdf.set_text_color(*_c(".index-subtitle", "color", (110, 110, 110)))
    pdf.cell(pdf.w - 2 * pdf.l_margin, s_size * 0.64,
             f"العدد الإجمالي: {len(outline)}  —  اضغط على أي اسم للانتقال إلى ملفه",
             align="R", new_x=XPos.LMARGIN, new_y=YPos.NEXT)
    pdf.ln(1)
    pdf.hline(color=_c(".index-rule", "border-color", (31, 78, 121)))

    gap = ST.mm(".index", "column-gap", 3)
    total_w = pdf.w - 2 * pdf.l_margin
    colw = (total_w - gap * (IDX_COLS - 1)) / IDX_COLS
    n_size = ST.pt(".index-number", "font-size", 11)
    nm_size = ST.pt(".index-name", "font-size", 13)
    jb_size = ST.pt(".index-job", "font-size", 9)
    w_num = max(8, n_size * 0.9)
    w_name = colw - w_num
    name_h, job_h = nm_size * 0.485, jb_size * 0.49
    first_top, other_top, _ = index_geometry(pdf.h)
    first_cap, other_cap = index_capacity(pdf.h)
    top, cap, pos = first_top, first_cap, 0
    alt_bg = ST.color(".index-row.alt", "background", (234, 241, 248))
    for n, sec in enumerate(outline, start=1):
        if pos >= cap:
            pdf.add_page()
            top, cap, pos = other_top, other_cap, 0
        rows = cap // IDX_COLS
        col, row = divmod(pos, rows)              # fill a column top->bottom, then the next one (to the left)
        xr = pdf.w - pdf.r_margin - col * (colw + gap)
        y = top + row * IDX_ROW_H
        link = pdf.add_link(page=sec.page_number)
        if row % 2 == 0:
            fill_rect(pdf, alt_bg, xr - colw, y, colw, IDX_ROW_H - 0.6)
        pdf.set_text_color(*_c(".index-number", "color", (110, 110, 110)))
        pdf.set_xy(xr - w_num, y + 1)
        fit_cell(pdf, w_num, 9, str(n), "", n_size, 8, "C")
        pdf.set_text_color(*_c(".index-name", "color", (31, 78, 121)))
        pdf.set_xy(xr - w_num - w_name, y)
        fit_cell(pdf, w_name, name_h, sec.name, "B", nm_size, 8, "R", link)
        pdf.set_text_color(*_c(".index-job", "color", (70, 70, 70)))
        pdf.set_xy(xr - w_num - w_name, y + name_h - 0.9)
        fit_cell(pdf, w_name, job_h, JOBS.get(sec.name + f"#{n}", ""), "", jb_size, 6.5, "R")
        pos += 1


JOBS = {}
NCOL, LABEL_SIZE, VAL_SIZE, LABEL_H, LINE_H = 4, 12.5, 18, 5.9, 8.3   # overwritten by apply_settings()
SCALE, BASE = 1.0, {"label": 12.5, "val": 18.0, "label_h": 5.9, "line_h": 8.3}
LABELS, GROUP_OPTS, ONE_PAGE, SHOW_COMPLETE = {}, {}, False, False


def set_scale(sc):
    """scale every field size (used by one-page mode)"""
    global SCALE, LABEL_SIZE, VAL_SIZE, LABEL_H, LINE_H
    SCALE = sc
    LABEL_SIZE, VAL_SIZE = BASE["label"] * sc, BASE["val"] * sc
    LABEL_H, LINE_H = BASE["label_h"] * sc, BASE["line_h"] * sc
HIDE_EMPTY = False


SETTINGS_FILE = APP_DIR / "settings.json"
STYLE_FILE = APP_DIR / "style.css"
DEFAULTS = {
    "css": "",               # path to a CSS design file ("" = style.css next to the script)
    "hide_empty": False,     # skip empty fields
    "fields": [],            # [] = all fields, otherwise list of header names (quick filter)
    "groups": [],            # custom groups: [{"title": "...", "fields": ["header", ...]}, ...]
                             # order of groups and of fields inside them = order in the PDF
                             # [] = the built-in groups
    "hidden": [],            # headers you never want printed (used together with "groups")
    "sheet": "",             # "" = first sheet
    "header_row": 0,         # 0 = detect the header row automatically, otherwise the row number
    "aliases": {},           # {"header in your file": "name the program should use"}
    "fuzzy_headers": True,   # also accept very close spellings of known headers
    # --- sort / filter / split
    "sort_by": [],           # headers, first = main key
    "sort_desc": False,
    "filters": [],           # [{"field": "...", "op": "equals", "value": "..."}]  (all must match)
    "split_by": "",          # one PDF per value of this header
    # --- privacy
    "mask": {},              # {"الرقم الوطني": 4}  show only the last 4 characters ("0" = hide all)
    "mask_char": "•",
    "pdf_password": "",      # never saved by the window; use --password or the window field
    "pdf_no_copy": False,
    "pdf_no_print": False,
    # --- layout extras
    "labels": {},            # {"header": "label printed in the PDF"}  (empty = original header)
    "one_page": False,       # shrink each profile until it fits one page
    "presets": {},           # {"name": {groups, hidden, labels, mask, one_page}}
    "preset": "",            # preset to use ("" = the layout stored in this file)
    "layout_file": "",       # a layout .json exported from the window
    # --- summary page
    "summary": False,
    "summary_fields": [],    # [] = department, category, gender, contract type (those that exist)
    # --- required fields / lists
    "required": [],          # headers that must be filled (completeness is measured on these only)
    "show_completeness": True,
    "check_lists": True,     # compare values with the lists sheet
    "lists_sheet": "خيارات",
    "lists_map": {           # list column in the lists sheet -> data header (when names differ)
        "مثبت_او_متعاقد": "مثبت / عقد",
        "الجهة الرئيسية": "الجهة(الوزارة) التابع لها",
        "الحالة": "حالة العامل الوظيفية",
    },
    "limit_rows": 0,         # preview: only the first N rows (not saved)
    # --- report
    "check_report": True,    # write <pdf name>_check.txt
    "check_only": False,     # only make the check report
    "font": "",              # path to an Arabic TTF ("" = from CSS / auto)
    "bold_font": "",
    # optional one-off overrides of the CSS design (null = use the CSS value)
    "columns": None,
    "label_size": None,
    "value_size": None,
}


def ensure_style_file():
    """create style.css from the built-in default if it does not exist yet"""
    if not STYLE_FILE.exists():
        from css_style import DEFAULT_CSS
        STYLE_FILE.write_text(DEFAULT_CSS.strip() + "\n", encoding="utf-8")


def resolve_css(cfg):
    if cfg.get("css"):
        return cfg["css"]
    ensure_style_file()
    return str(STYLE_FILE)


def load_settings(path=None):
    cfg = dict(DEFAULTS)
    path = Path(path) if path else SETTINGS_FILE
    if path.exists():
        try:
            import json
            cfg.update(json.loads(path.read_text(encoding="utf-8")))
        except Exception as e:                      # bad file -> use defaults
            print(f"تنبيه: تعذرت قراءة {path}: {e}", file=sys.stderr)
    return cfg


def save_settings(cfg, path=None):
    import json
    path = Path(path) if path else SETTINGS_FILE
    cfg = {k: v for k, v in cfg.items() if k not in ("pdf_password", "limit_rows")}   # never store the password
    path.write_text(json.dumps(cfg, ensure_ascii=False, indent=2), encoding="utf-8")


DEFAULT_HIDDEN = ("مدقق", "تسلسل مخصص")


def resolve_sections(headers, cfg):
    """custom groups from settings (cfg['groups']) or the built-in groups"""
    if not cfg.get("groups"):
        return build_sections(headers)
    hs, hidden, used, out = set(headers), set(cfg.get("hidden") or []), set(), []
    for g in cfg["groups"]:
        cols = [c for c in g.get("fields", []) if c in hs and c not in used and c != NAME_COL]
        used.update(cols)
        if cols:
            out.append((g.get("title", ""), cols))
    rest = [h for h in headers if h not in used and h not in hidden and h != NAME_COL]
    if rest:                                   # new columns added to the Excel later
        out.append((OTHER_TITLE, rest))
    return out


def layout_for_editor(headers, cfg):
    """-> (groups [(title, [headers])], unused [headers]) for the GUI editor (empty groups kept)"""
    hs = [h for h in headers if h != NAME_COL]
    if not cfg.get("groups"):
        groups = [(t, c) for t, c in build_sections(headers)]
        used = {c for _, cols in groups for c in cols}
        return groups, [h for h in hs if h not in used]
    hset, used, groups = set(hs), set(), []
    for g in cfg["groups"]:
        cols = [c for c in g.get("fields", []) if c in hset and c not in used]
        used.update(cols)
        groups.append((g.get("title", ""), cols))
    hidden = [h for h in hs if h in set(cfg.get("hidden") or []) and h not in used]
    new = [h for h in hs if h not in used and h not in hidden]
    if new:
        for i, (t, c) in enumerate(groups):
            if t == OTHER_TITLE:
                groups[i] = (t, c + new)
                break
        else:
            groups.append((OTHER_TITLE, new))
    return groups, hidden


def apply_settings(cfg):
    global NCOL, LABEL_SIZE, VAL_SIZE, LABEL_H, LINE_H, HIDE_EMPTY, IDX_COLS, IDX_ROW_H
    ncol = cfg.get("columns") or ST.int_(".profile", "columns", 4)
    NCOL = max(1, min(6, int(ncol)))
    LABEL_SIZE = float(cfg.get("label_size") or ST.pt(".label", "font-size", 12.5))
    VAL_SIZE = float(cfg.get("value_size") or ST.pt(".value", "font-size", 18))
    LABEL_H = ST.mm(".label", "line-height", round(LABEL_SIZE * 0.47, 2))
    LINE_H = ST.mm(".value", "line-height", round(VAL_SIZE * 0.46, 2))
    BASE.update(label=LABEL_SIZE, val=VAL_SIZE, label_h=LABEL_H, line_h=LINE_H)
    global LABELS, GROUP_OPTS, ONE_PAGE, SHOW_COMPLETE
    LABELS = {k: v for k, v in (cfg.get("labels") or {}).items() if str(v).strip()}
    GROUP_OPTS = {g.get("title", ""): {"columns": g.get("columns"), "color": g.get("color")}
                  for g in (cfg.get("groups") or [])}
    ONE_PAGE = bool(cfg.get("one_page"))
    SHOW_COMPLETE = bool(cfg.get("required")) and bool(cfg.get("show_completeness", True))
    set_scale(1.0)
    HIDE_EMPTY = bool(cfg["hide_empty"])
    IDX_COLS = max(1, min(6, ST.int_(".index", "columns", 3)))
    IDX_ROW_H = ST.mm(".index", "row-height", 11.0)


LAYOUT_KEYS = ("groups", "hidden", "labels", "mask", "one_page")
RECENT_FILE = APP_DIR / "recent.json"
DEFAULT_SUMMARY = ["مكان العمل (القسم )", "الفئة", "الجنس", "مثبت / عقد"]


def read_layout_file(path):
    import json
    data = json.loads(Path(path).read_text(encoding="utf-8"))
    return data.get("layout", data) if isinstance(data, dict) else {}


def apply_layout_overlay(cfg):
    """layout from a file or a named preset replaces groups/hidden/labels/mask/one_page"""
    lay = None
    if cfg.get("layout_file"):
        lay = read_layout_file(cfg["layout_file"])
    elif cfg.get("preset"):
        lay = (cfg.get("presets") or {}).get(cfg["preset"])
        if lay is None:
            raise ValueError(f"القالب غير موجود: {cfg['preset']}")
    if lay:
        cfg = dict(cfg)
        for k in LAYOUT_KEYS:
            if k in lay:
                cfg[k] = lay[k]
    return cfg


def load_recent():
    try:
        import json
        items = json.loads(RECENT_FILE.read_text(encoding="utf-8"))
        return [p for p in items if os.path.exists(p)]
    except Exception:
        return []


def add_recent(path, keep=8):
    try:
        import json
        items = [p for p in load_recent() if os.path.abspath(p) != os.path.abspath(path)]
        items.insert(0, os.path.abspath(path))
        RECENT_FILE.write_text(json.dumps(items[:keep], ensure_ascii=False, indent=1), encoding="utf-8")
    except Exception:
        pass


def inspect_file(excel, cfg=None):
    cfg = dict(DEFAULTS, **(cfg or {}))
    return load_data(excel, cfg)


def list_headers(excel, sheet=None, cfg=None):
    cfg = dict(DEFAULTS, **(cfg or {}))
    if sheet:
        cfg["sheet"] = sheet
    info = load_data(excel, cfg)
    return info["headers"], build_sections(info["headers"]), info["sheet"]


def render_summary(pdf, rows, headers, cfg):
    """one summary page after the index: counts + bar charts"""
    from collections import Counter
    fields = [f for f in (cfg.get("summary_fields") or DEFAULT_SUMMARY) if f in headers]
    L = pdf.l_margin
    W = pdf.w - 2 * L
    t_size = ST.pt(".summary-title", "font-size", 22)
    txt_size = ST.pt(".summary-text", "font-size", 10.5)
    pdf.set_text_color(*_c(".summary-title", "color", (31, 78, 121)))
    pdf.set_font("ar", "B", t_size)
    pdf.set_xy(L, pdf.get_y())
    pdf.cell(W, t_size * 0.54, ST.text(".summary-title", "content", "ملخص العاملين"), align="R",
             new_x=XPos.LMARGIN, new_y=YPos.NEXT)
    pdf.set_font("ar", "", txt_size + 1)
    pdf.set_text_color(*_c(".summary-text", "color", (0, 0, 0)))
    lines = [f"عدد العاملين: {len(rows)}"]
    req = cfg.get("required") or []
    if req and rows and rows[0].get("_pct") is not None:
        done = sum(1 for r in rows if not r.get("_missing"))
        avg = round(sum(r["_pct"] for r in rows) / len(rows))
        lines.append(f"الملفات المكتملة (الحقول المطلوبة): {done} من {len(rows)} — متوسط الاكتمال {avg}%")
    for ln in lines:
        pdf.cell(W, (txt_size + 1) * 0.55, ln, align="R", new_x=XPos.LMARGIN, new_y=YPos.NEXT)
    pdf.ln(1)
    pdf.hline(color=_c(".index-rule", "border-color", (31, 78, 121)))

    gap = 5
    bw = (W - gap) / 2
    xcols = [pdf.w - pdf.r_margin - bw, L]
    row_h, title_h = 7.0, 8.5
    bar_col = _c(".summary-bar", "background", (31, 78, 121))
    block_bg = ST.color(".summary-block-title", "background", (234, 241, 248))
    block_fg = _c(".summary-block-title", "color", (31, 78, 121))
    y = pdf.get_y() + 4
    bottom = pdf.h - pdf.bottom_mm

    def data(field):
        c = Counter((r.get(field, "").strip() or "غير محدد") for r in rows)
        items = sorted(c.items(), key=lambda kv: (-kv[1], kv[0]))
        if len(items) > 10:
            rest = sum(v for _, v in items[9:])
            items = items[:9] + [(f"أخرى ({len(items) - 9})", rest)]
        return items

    for i in range(0, len(fields), 2):
        pair = [(f, data(f)) for f in fields[i:i + 2]]
        h = max(title_h + len(it) * row_h + 3 for _, it in pair)
        if y + h > bottom:
            pdf.add_page()
            y = pdf.t_margin
        for k, (field, items) in enumerate(pair):
            x = xcols[k]
            if block_bg:
                pdf.set_fill_color(*block_bg)
                pdf.rect(x, y, bw, title_h, style="F")
            pdf.set_text_color(*block_fg)
            pdf.set_font("ar", "B", ST.pt(".summary-block-title", "font-size", 13))
            pdf.set_xy(x, y)
            pdf.cell(bw, title_h, "  " + disp(field) + "  ", align="R")
            top = max(v for _, v in items)
            lab_w, cnt_w = bw * 0.40, 24
            bar_w = bw - lab_w - cnt_w - 2
            for j, (label, count) in enumerate(items):
                yy = y + title_h + 1.5 + j * row_h
                pdf.set_text_color(*_c(".summary-text", "color", (0, 0, 0)))
                pdf.set_xy(x + bw - lab_w, yy)
                size = txt_size
                pdf.set_font("ar", "", size)
                while size > 6.5 and pdf.get_string_width(label) > lab_w - 1:
                    size -= 0.5
                    pdf.set_font("ar", "", size)
                pdf.cell(lab_w, row_h - 1, label, align="R")
                length = max(0.8, bar_w * count / top)
                pdf.set_fill_color(*bar_col)
                bx = x + bw - lab_w - length
                pdf.rect(bx, yy + 1.2, length, row_h - 3.4, style="F")
                pdf.set_font("ar", "", txt_size - 0.5)
                pdf.set_xy(bx - cnt_w, yy)
                pdf.cell(cnt_w, row_h - 1, f"{count} ({round(100 * count / len(rows))}%)", align="R")
        y += h + 3
    pdf.summary_used = True


def _make_pdf(rows, headers, sections, font, bold, out, cfg, progress=None):
    pdf = ProfilePDF(font, bold, "ملفات العاملين")
    if cfg.get("pdf_password"):
        from fpdf.enums import AccessPermission, EncryptionMethod
        perms = AccessPermission.all()
        if cfg.get("pdf_no_copy"):
            perms &= ~(AccessPermission.COPY | AccessPermission.COPY_FOR_ACCESSIBILITY)
        if cfg.get("pdf_no_print"):
            perms &= ~(AccessPermission.PRINT_LOW_RES | AccessPermission.PRINT_HIGH_RES)
        try:
            pdf.set_encryption(owner_password=cfg["pdf_password"], user_password=cfg["pdf_password"],
                               encryption_method=EncryptionMethod.AES_128, permissions=perms)
        except ImportError:
            raise RuntimeError("تشفير الـ PDF يحتاج:  pip install cryptography")
    pdf.add_page()
    idx_start = pdf.page_no()
    idx_pages = index_pages_needed(len(rows), pdf.h)
    pdf.insert_toc_placeholder(render_index, pages=idx_pages)
    # fpdf2 < 2.9: insert_toc_placeholder()'s page break is a no-op while
    # auto_page_break is off (ProfilePDF disables it), so the first worker
    # would be drawn on top of the index page and the index itself lost.
    # Advance to the first page after the placeholder if the break did not
    # happen (a no-op on newer fpdf2, which already moved past it).
    while pdf.page_no() < idx_start + idx_pages:
        pdf.add_page()
    pdf.index_link = pdf.add_link(page=1)
    pdf.summary_used = False
    if cfg.get("summary"):
        render_summary(pdf, rows, headers, cfg)
    JOBS.clear()
    for i, rec in enumerate(rows, start=1):
        JOBS[worker_name(rec) + f"#{i}"] = " - ".join(
            x for x in (rec.get(c, "") for c in INDEX_EXTRA_COLS) if x)
        render_worker(pdf, rec, i, sections, headers)
        if progress:
            progress(1)
    pdf.output(out)
    return pdf.page_no()


def run(excel, output=None, cfg=None, log=print, progress=None):
    """Generate the PDF(s). Used by both the command line and the GUI.
    -> {"files": [...], "report": path or None, "counts": {...}, "info": {...}}"""
    global ST
    cfg = dict(DEFAULTS, **(cfg or {}))
    cfg = apply_layout_overlay(cfg)
    ST = Style.load(resolve_css(cfg))
    apply_settings(cfg)
    info = load_data(excel, cfg)
    headers, workers = info["headers"], info["workers"]
    if not workers:
        raise ValueError(f"لا توجد صفوف بيانات تحت العناوين في الورقة '{info['sheet']}' "
                         f"(صف العناوين المعتمد: {info['header_row']}). أضف العاملين ثم أعد التشغيل.")
    D.normalize_dates(workers, headers)
    required = [h for h in (cfg.get("required") or []) if h in headers]
    cfg["required"] = required
    D.completeness(workers, required)
    base = output or str(Path(excel).with_suffix("")) + "_profiles.pdf"
    result = {"files": [], "report": None, "counts": {}, "info": info}
    log(f"الورقة «{info['sheet']}» — صف العناوين {info['header_row']} "
        f"({'تلقائي' if info['header_auto'] else 'يدوي'}) — {len(workers)} صفاً")

    if cfg["check_report"] or cfg["check_only"]:
        extra, info_lines = [], []
        if cfg.get("check_lists"):
            lists = D.load_option_lists(excel, cfg.get("lists_sheet") or "خيارات")
            if lists:
                mapping, info_lines = D.map_lists(lists, headers, cfg.get("lists_map"))
                extra = D.check_option_values(workers, mapping, lists, worker_name)
        text, counts = D.build_report(info, workers, worker_name, headers, extra, info_lines, required)
        rp = str(Path(base).with_suffix("")) + "_check.txt"
        Path(rp).write_text(text, encoding="utf-8")
        result["report"], result["counts"] = rp, counts
        n = sum(counts.values())
        log(f"تقرير الفحص: {n} ملاحظة  ←  {rp}")
        if cfg["check_only"]:
            return result

    rows = D.apply_filters(workers, cfg["filters"])
    if not rows:
        raise ValueError("لا توجد صفوف تطابق شروط التصفية")
    if len(rows) != len(workers):
        log(f"بعد التصفية: {len(rows)} من {len(workers)}")
    rows = D.sort_workers(rows, [k for k in cfg["sort_by"] if k in headers], cfg["sort_desc"])
    if cfg.get("limit_rows"):
        rows = rows[:int(cfg["limit_rows"])]

    css_font = ST.text("body", "font-family", "")
    css_bold = ST.text("body", "font-family-bold", "")
    font, bold = find_fonts(cfg["font"] or css_font or None, cfg["bold_font"] or css_bold or None)
    sections = resolve_sections(headers, cfg)
    if cfg["fields"]:
        sections = select_fields(sections, headers, cfg["fields"])
        if not sections:
            raise ValueError("لم يتم العثور على أي عنوان مطابق للحقول المختارة")

    split = cfg["split_by"] if cfg["split_by"] in headers else ""
    parts = D.split_groups(rows, split) if split else {None: rows}
    done_so_far = [0]
    if progress:
        progress(0, len(rows))

    def step(n):
        done_so_far[0] += n
        progress(done_so_far[0], len(rows))
    for key, subset in parts.items():
        out = base if key is None else (
            str(Path(base).with_suffix("")) + "_" + D.safe_filename(key) + ".pdf")
        masked = D.apply_masks(subset, cfg["mask"], cfg["mask_char"])
        pages = _make_pdf(masked, headers, sections, font, bold, out, cfg, step if progress else None)
        result["files"].append(out)
        log(f"تم إنشاء الملف: {out}  ({len(subset)} عامل، {pages} صفحة)")
    return result


def main():
    ap = argparse.ArgumentParser(
        description="Excel -> one interactive PDF of worker profiles. "
                    "Defaults come from settings.json (edit it, or use profiles_gui.py).")
    ap.add_argument("excel", help="input file: .xlsx .xlsm .xls .csv .tsv .txt")
    ap.add_argument("-o", "--output", help="output PDF (default: <excel name>_profiles.pdf)")
    ap.add_argument("--settings", help="settings file (default: settings.json next to the script)")
    ap.add_argument("--sheet", help="sheet name (default: first sheet)")
    ap.add_argument("--font", help="path to a TTF font with Arabic support")
    ap.add_argument("--bold-font", help="path to the bold TTF (optional)")
    ap.add_argument("--fields", nargs="+", metavar="HEADER",
                    help="print only these headers (exact or partial text; spaces with quotes, "
                         "or commas). Overrides settings.json")
    ap.add_argument("--css", help="CSS design file (default: style.css next to the script)")
    ap.add_argument("--columns", type=int, help="columns per profile (overrides the CSS)")
    ap.add_argument("--label-size", type=float, help="font size of field names")
    ap.add_argument("--value-size", type=float, help="font size of values")
    ap.add_argument("--hide-empty", action="store_true", help="skip empty fields")
    ap.add_argument("--header-row", type=int, help="row number of the headers (default: automatic)")
    ap.add_argument("--alias", action="append", metavar="'YOUR HEADER=NAME'",
                    help="treat a header of your file as a known one, e.g. --alias 'الجوال=الموبايل'")
    ap.add_argument("--sort-by", nargs="+", metavar="HEADER", help="sort by these headers")
    ap.add_argument("--desc", action="store_true", help="descending sort")
    ap.add_argument("--filter", action="append", metavar="EXPR",
                    help="keep rows matching: 'H=value' 'H=a|b' 'H!=value' 'H~contains' 'H!~not' "
                         "'H^=starts' 'H?' (not empty) 'H!?' (empty); repeat for several (AND)")
    ap.add_argument("--split-by", metavar="HEADER", help="one PDF per value of this header")
    ap.add_argument("--mask", action="append", metavar="'HEADER=N'",
                    help="show only the last N characters of a field (N=0 hides it), e.g. --mask 'الرقم الوطني=4'")
    ap.add_argument("--mask-char", help="character used for hidden digits (default •)")
    ap.add_argument("--password", nargs="?", const="__ask__", help="encrypt the PDF (no value = ask)")
    ap.add_argument("--no-copy", action="store_true", help="forbid copying text from the PDF")
    ap.add_argument("--no-print", action="store_true", help="forbid printing the PDF")
    ap.add_argument("--no-report", action="store_true", help="do not write the check report")
    ap.add_argument("--preset", help="use a named layout preset saved in settings.json")
    ap.add_argument("--layout", metavar="FILE", help="use a layout .json exported from the window")
    ap.add_argument("--label", action="append", metavar="'HEADER=PRINTED LABEL'",
                    help="print a header under another name (optional, repeatable)")
    ap.add_argument("--one-page", action="store_true", help="shrink each profile to fit one page")
    ap.add_argument("--summary", action="store_true", help="add a summary page after the index")
    ap.add_argument("--summary-fields", nargs="+", metavar="HEADER", help="fields counted in the summary")
    ap.add_argument("--required", nargs="+", metavar="HEADER", help="required fields (completeness check)")
    ap.add_argument("--lists-sheet", help="sheet that holds the allowed values (default: خيارات)")
    ap.add_argument("--no-lists-check", action="store_true", help="do not compare values with the lists sheet")
    ap.add_argument("--check-only", action="store_true", help="only write the check report")
    ap.add_argument("--list-fields", action="store_true",
                    help="print the Excel headers (grouped) and exit")
    args = ap.parse_args()

    cfg = load_settings(args.settings)
    if args.sheet: cfg["sheet"] = args.sheet
    if args.css: cfg["css"] = args.css
    if args.font: cfg["font"] = args.font
    if args.bold_font: cfg["bold_font"] = args.bold_font
    if args.fields: cfg["fields"] = [t for a in args.fields for t in a.split(",")]
    if args.columns: cfg["columns"] = args.columns
    if args.label_size: cfg["label_size"] = args.label_size
    if args.value_size: cfg["value_size"] = args.value_size
    if args.hide_empty: cfg["hide_empty"] = True
    if args.header_row: cfg["header_row"] = args.header_row
    if args.alias:
        cfg["aliases"] = dict(cfg.get("aliases") or {})
        for a in args.alias:
            k, _, v = a.partition("=")
            cfg["aliases"][k.strip()] = v.strip()
    if args.sort_by: cfg["sort_by"] = args.sort_by
    if args.desc: cfg["sort_desc"] = True
    if args.filter:
        try:
            cfg["filters"] = [D.parse_filter_expr(x) for x in args.filter]
        except ValueError as e:
            sys.exit(str(e))
    if args.split_by: cfg["split_by"] = args.split_by
    if args.mask:
        cfg["mask"] = dict(cfg.get("mask") or {})
        for m in args.mask:
            k, _, v = m.rpartition("=")
            cfg["mask"][k.strip()] = int(v)
    if args.mask_char: cfg["mask_char"] = args.mask_char
    if args.password:
        import getpass
        cfg["pdf_password"] = getpass.getpass("كلمة سر الـ PDF: ") if args.password == "__ask__" else args.password
    if args.no_copy: cfg["pdf_no_copy"] = True
    if args.no_print: cfg["pdf_no_print"] = True
    if args.no_report: cfg["check_report"] = False
    if args.check_only: cfg["check_only"] = True
    if args.preset: cfg["preset"] = args.preset
    if args.layout: cfg["layout_file"] = args.layout
    if args.label:
        cfg["labels"] = dict(cfg.get("labels") or {})
        for lb in args.label:
            k, _, v = lb.partition("=")
            cfg["labels"][k.strip()] = v.strip()
    if args.one_page: cfg["one_page"] = True
    if args.summary: cfg["summary"] = True
    if args.summary_fields: cfg["summary_fields"] = args.summary_fields
    if args.required: cfg["required"] = args.required
    if args.lists_sheet: cfg["lists_sheet"] = args.lists_sheet
    if args.no_lists_check: cfg["check_lists"] = False

    if args.list_fields:
        hdrs, _, _ = list_headers(args.excel, cfg["sheet"], cfg)
        sections = resolve_sections(hdrs, cfg)
        for title, cols in sections:
            print(f"\n[{title}]")
            for c in cols:
                print("  -", c)
        return
    try:
        run(args.excel, args.output, cfg)
    except (ValueError, RuntimeError) as e:
        sys.exit(str(e))


if __name__ == "__main__":
    main()
