# -*- coding: utf-8 -*-
"""
Tiny CSS reader used by make_profiles.py to style the PDF.

This is NOT a browser: only the selectors and properties listed in style.css are
understood.  A selector matches by its exact text (no inheritance / cascade between
different selectors); if the same selector appears twice, the later rule wins.
Anything missing from your CSS falls back to the built-in default below.

Supported value types
  colors  : #rgb  #rrggbb  rgb(r,g,b)  white black ... or var(--name)
  lengths : 12mm  1.2cm  10pt  12px  0.5in  (a bare number means mm)
  font    : 12pt  16px   (a bare number means pt)
  text    : "quoted text"  (for the `content` property)
"""
import re
from pathlib import Path

DEFAULT_CSS = r'''
/* =====================================================================
   style.css - تصميم ملف الـ PDF / PDF design file
   ---------------------------------------------------------------------
   ملاحظات مهمة / IMPORTANT NOTES
   1. هذا جزء مبسّط من CSS وليس متصفحاً: تعمل فقط المحددات (selectors)
      والخصائص المكتوبة في هذا الملف. إضافة محدد جديد لا يؤثر على شيء.
      This is a small CSS subset, not a browser: only the selectors and
      properties already listed here have an effect.
   2. المحدد يُطابَق بنصه الكامل ولا يوجد توريث بين المحددات
      (مثلاً .value.empty لا يرث من .value). إذا تكرر المحدد فآخر قاعدة تفوز.
      A selector matches by its exact text; there is no inheritance between
      selectors (.value.empty does not inherit from .value). If a selector is
      repeated, the last rule wins.
   3. أي قاعدة أو خاصية تحذفها تعود إلى القيمة الافتراضية المدمجة في البرنامج.
      To restore the original design delete this file: it is recreated on
      the next run. Anything you remove falls back to the built-in default.
   4. الألوان: #rgb  #rrggbb  rgb(r,g,b)  أسماء مثل white/black/red  أو
      var(--name) لاستخدام متغير من :root.  Colors: hex, rgb(), a few names,
      or var(--name) for a variable defined in :root.
   5. الأطوال (height, margin, gap, row-height): mm  cm  pt  px  in
      (الرقم بلا وحدة = mm).  حجم الخط font-size: pt أو px (بلا وحدة = pt).
      Lengths: mm cm pt px in (bare number = mm). font-size: pt or px
      (bare number = pt).
   6. النص content يُكتب بين علامتي تنصيص: content: "نص".
   7. margin في @page بالترتيب: أعلى  يمين  أسفل  يسار.
      @page margin order: top right bottom left.
   8. عدد الأعمدة columns: داخل ملف العامل 1-6، وفي الفهرس 1-6.
      Columns: 1-6 for both the profile and the index.
   9. الخط: font-family: "Tajawal" أو "Arial" أو "Tahoma" أو "Segoe UI" أو مسار .ttf.
      Font: "Tajawal" (bundled in the fonts folder), "Arial", "Tahoma", "Segoe UI" or a .ttf path.
  10. استخدم ملف تصميم آخر بدون تغيير هذا الملف:
      python make_profiles.py file.xlsx --css my_design.css
   ===================================================================== */

/* ===== ألوان عامة / Global colors ===== */
:root {
  --primary: #1f4e79;   /* الأزرق الرئيسي */
  --light:   #eaf1f8;   /* خلفية العناوين والصفوف المتناوبة */
  --grey:    #6e6e6e;   /* لون أسماء الحقول */
  --line:    #c8d2dc;   /* خطوط الفصل */
  --text:    #000000;   /* لون القيم */
  --muted:   #aaaaaa;   /* لون الحقول الفارغة */
}

/* ===== الصفحة / Page: margin = top right bottom left ===== */
@page { margin: 8mm 6mm 9mm 6mm; }

/* ===== الخط / Font =====
   "Tajawal" (مرفق في مجلد fonts - يظهر نفسه على كل جهاز) | "Arial" | "Tahoma" | "Segoe UI"
   | مسار ملف خط .ttf  | فارغ = اختيار تلقائي.   font-family-bold اختياري (مسار الخط العريض). */
body { font-family: "Tajawal"; font-family-bold: ""; }

/* ===== صفحة العامل / Worker profile ===== */
.profile { columns: 4; column-gap: 3mm; section-gap: 1.5mm; }

.header { background: var(--primary); color: #ffffff; height: 13.5mm; font-size: 16pt; }
.header .subtitle { color: #ffffff; font-size: 9.5pt; }
.back-button { background: #ffffff; color: var(--primary); font-size: 9.5pt;
               content: "العودة إلى الفهرس"; }

.section-title { background: var(--light); color: var(--primary); font-size: 16pt; height: 8.5mm; }

.label { color: var(--grey); font-size: 12.5pt; }
.value { color: var(--text); font-size: 18pt; }
.value.empty { color: var(--muted); content: "—"; }
.field { border-color: var(--line); }
.footer { color: var(--grey); font-size: 8pt; }

/* ===== صفحة الملخص / Summary page ===== */
.summary-title { color: var(--primary); font-size: 22pt; content: "ملخص العاملين"; }
.summary-block-title { color: var(--primary); background: var(--light); font-size: 13pt; }
.summary-text { color: var(--text); font-size: 10.5pt; }
.summary-bar { background: var(--primary); }
.missing { color: #b00020; font-size: 10pt; content: "حقول مطلوبة ناقصة:"; }

/* ===== الفهرس / Index ===== */
.index { columns: 3; column-gap: 3mm; row-height: 11mm; }
.index-title { color: var(--primary); font-size: 24pt; content: "فهرس العاملين"; }
.index-subtitle { color: var(--grey); font-size: 11pt; }
.index-rule { border-color: var(--primary); }
.index-row.alt { background: var(--light); }
.index-number { color: var(--grey); font-size: 11pt; }
.index-name { color: var(--primary); font-size: 13pt; }
.index-job { color: #464646; font-size: 9pt; }
'''

NAMED = {
    "white": (255, 255, 255), "black": (0, 0, 0), "red": (200, 30, 30),
    "green": (30, 130, 60), "blue": (30, 70, 200), "grey": (128, 128, 128),
    "gray": (128, 128, 128), "orange": (230, 130, 20), "yellow": (240, 200, 30),
    "purple": (110, 50, 150), "teal": (0, 128, 128), "navy": (0, 0, 128),
    "brown": (120, 70, 30), "pink": (230, 100, 150), "transparent": None,
}


def _strip_comments(t):
    return re.sub(r"/\*.*?\*/", "", t, flags=re.S)


def _norm_sel(s):
    return re.sub(r"\s+", " ", s.strip())


def parse_css(text):
    """-> list of (selector, {prop: value})"""
    rules = []
    for sels, body in re.findall(r"([^{}]+)\{([^{}]*)\}", _strip_comments(text)):
        props = {}
        # split on ; that are not inside quotes
        for decl in re.findall(r'(?:[^;"]|"[^"]*")+', body):
            if ":" not in decl:
                continue
            k, v = decl.split(":", 1)
            props[k.strip().lower()] = v.strip()
        for sel in sels.split(","):
            if sel.strip():
                rules.append((_norm_sel(sel), props))
    return rules


class Style:
    def __init__(self, *css_texts):
        self.rules = []
        for t in css_texts:
            self.rules += parse_css(t)
        self.vars = {}
        for sel, props in self.rules:
            if sel == ":root":
                for k, v in props.items():
                    if k.startswith("--"):
                        self.vars[k] = v

    @classmethod
    def load(cls, user_css_path=None):
        """built-in default first, then the user's file on top of it"""
        texts = [DEFAULT_CSS]
        if user_css_path and Path(user_css_path).exists():
            texts.append(Path(user_css_path).read_text(encoding="utf-8"))
        return cls(*texts)

    # -- raw lookup ---------------------------------------------------
    def raw(self, sel, prop, default=None):
        sel = _norm_sel(sel)
        val = default
        for s, props in self.rules:
            if s == sel and prop in props:
                val = props[prop]
        if isinstance(val, str):
            m = re.fullmatch(r"var\((--[\w-]+)\)", val.strip())
            if m:
                val = self.vars.get(m.group(1), default)
        return val

    # -- typed lookups ------------------------------------------------
    def color(self, sel, prop, default=(0, 0, 0)):
        v = self.raw(sel, prop)
        c = self._parse_color(v)
        return default if c is False else c

    @staticmethod
    def _parse_color(v):
        if v is None:
            return False
        v = v.strip().lower()
        if v in NAMED:
            return NAMED[v]
        m = re.fullmatch(r"#([0-9a-f]{3}|[0-9a-f]{6})", v)
        if m:
            h = m.group(1)
            if len(h) == 3:
                h = "".join(ch * 2 for ch in h)
            return tuple(int(h[i:i + 2], 16) for i in (0, 2, 4))
        m = re.fullmatch(r"rgb\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)\s*\)", v)
        if m:
            return tuple(min(255, int(x)) for x in m.groups())
        return False

    @staticmethod
    def _num_unit(v, bare):
        m = re.fullmatch(r"(-?[\d.]+)\s*(mm|cm|pt|px|in)?", str(v).strip().lower())
        if not m:
            return None
        n, u = float(m.group(1)), m.group(2) or bare
        return n, u

    def mm(self, sel, prop, default):
        v = self.raw(sel, prop)
        r = self._num_unit(v, "mm") if v is not None else None
        if not r:
            return default
        n, u = r
        return n * {"mm": 1, "cm": 10, "pt": 0.3528, "px": 0.2646, "in": 25.4}[u]

    def pt(self, sel, prop, default):
        v = self.raw(sel, prop)
        r = self._num_unit(v, "pt") if v is not None else None
        if not r:
            return default
        n, u = r
        return n * {"pt": 1, "px": 0.75, "mm": 2.835, "cm": 28.35, "in": 72}[u]

    def int_(self, sel, prop, default):
        v = self.raw(sel, prop)
        try:
            return int(float(str(v).strip()))
        except (TypeError, ValueError):
            return default

    def text(self, sel, prop, default=""):
        v = self.raw(sel, prop)
        if v is None:
            return default
        v = v.strip()
        if len(v) >= 2 and v[0] == v[-1] and v[0] in "\"'":
            v = v[1:-1]
        return v

    def margin(self, sel="@page", default=(8, 6, 16, 6)):
        """margin shorthand -> (top, right, bottom, left) in mm"""
        v = self.raw(sel, "margin")
        if not v:
            return default
        parts = []
        for p in v.split():
            r = self._num_unit(p, "mm")
            if not r:
                return default
            n, u = r
            parts.append(n * {"mm": 1, "cm": 10, "pt": 0.3528, "px": 0.2646, "in": 25.4}[u])
        if len(parts) == 1:
            return (parts[0],) * 4
        if len(parts) == 2:
            return (parts[0], parts[1], parts[0], parts[1])
        if len(parts) == 4:
            return tuple(parts)
        return default
