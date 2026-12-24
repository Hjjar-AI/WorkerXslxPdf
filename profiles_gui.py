#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Window for make_profiles.py (keep all the files in the same folder).

  python profiles_gui.py

* Drag an Excel/CSV file onto the window (needs `pip install tkinterdnd2`) or use the buttons / "recent files".
* Tab 1  - groups and fields: drag & drop, columns per group, colour per group, printed labels, layout presets,
           export / import a layout.
* Tab 2  - sort, filter, split.     Tab 3 - privacy.     Tab 4 - required fields, lists check, summary page.
* "معاينة أول ملف" builds only the first profile and opens it, "إنشاء PDF" builds everything (with a progress bar).
"""
import json
import os
import queue
import sys
import tempfile
import threading
import tkinter as tk
from tkinter import colorchooser, filedialog, messagebox, simpledialog, ttk

import data_tools as D
import make_profiles as mp

try:                                        # optional: drag & drop of files onto the window
    from tkinterdnd2 import DND_FILES, TkinterDnD
    _Base, HAS_DND = TkinterDnD.Tk, True
except Exception:
    _Base, HAS_DND = tk.Tk, False

FONT = ("Tahoma", 10)
UNUSED = "unused"
UNUSED_TITLE = "غير مستخدمة (لن تُطبع)"
EXTS = (".xlsx", ".xlsm", ".xls", ".csv", ".tsv", ".txt")


class App(_Base):
    def __init__(self):
        super().__init__()
        self.title("مولّد ملفات العاملين PDF")
        self.geometry("1180x800")
        self.cfg = mp.load_settings()
        mp.ensure_style_file()
        self.excel = tk.StringVar()
        self.sheet = tk.StringVar(value=self.cfg["sheet"])
        self.css = tk.StringVar(value=self.cfg["css"] or str(mp.STYLE_FILE))
        self.hide_empty = tk.BooleanVar(value=self.cfg["hide_empty"])
        self.header_row = tk.IntVar(value=self.cfg.get("header_row") or 0)
        self.check_report = tk.BooleanVar(value=self.cfg.get("check_report", True))
        self.one_page = tk.BooleanVar(value=self.cfg.get("one_page", False))
        self.summary = tk.BooleanVar(value=self.cfg.get("summary", False))
        self.check_lists = tk.BooleanVar(value=self.cfg.get("check_lists", True))
        self.lists_sheet = tk.StringVar(value=self.cfg.get("lists_sheet", "خيارات"))
        sb = self.cfg.get("sort_by") or []
        self.sort1 = tk.StringVar(value=sb[0] if sb else "")
        self.sort2 = tk.StringVar(value=sb[1] if len(sb) > 1 else "")
        self.sort_desc = tk.BooleanVar(value=self.cfg.get("sort_desc", False))
        self.split_by = tk.StringVar(value=self.cfg.get("split_by", ""))
        self.password = tk.StringVar()
        self.no_copy = tk.BooleanVar(value=self.cfg.get("pdf_no_copy", False))
        self.no_print = tk.BooleanVar(value=self.cfg.get("pdf_no_print", False))
        self.mask_char = tk.StringVar(value=self.cfg.get("mask_char", "•"))
        self.preset_var = tk.StringVar()
        self.presets = dict(self.cfg.get("presets") or {})
        self.headers = []
        self.report_path = None
        self.last_pdf = None
        self.drag = None
        self.gmeta = {}                 # group iid -> {"columns": int|None, "color": "#hex"|None}
        self.labels = dict(self.cfg.get("labels") or {})
        self.masks = dict(self.cfg.get("mask") or {})
        self.filters = list(self.cfg.get("filters") or [])
        self.q = queue.Queue()
        self.busy = False
        self._n = 0
        self.status = tk.StringVar(value="اختر ملف Excel أو CSV للبدء"
                                   + (" — أو اسحبه وأفلته هنا" if HAS_DND else ""))
        self._build()
        if HAS_DND:
            self.drop_target_register(DND_FILES)
            self.dnd_bind("<<Drop>>", self.on_drop)
        self.after(100, self.poll)

    # ------------------------------------------------------------------ UI
    def _build(self):
        pad = {"padx": 8, "pady": 4}
        style = ttk.Style(self)
        style.configure("Treeview", rowheight=26, font=("Tahoma", 11))

        top = ttk.Frame(self)
        top.pack(fill="x", **pad)
        ttk.Button(top, text="استعراض...", command=self.pick_excel).pack(side="right")
        ttk.Entry(top, textvariable=self.excel, justify="right").pack(
            side="right", fill="x", expand=True, padx=6)
        ttk.Label(top, text="الملف:", font=FONT).pack(side="right")

        row2 = ttk.Frame(self)
        row2.pack(fill="x", **pad)
        self.sheet_box = ttk.Combobox(row2, textvariable=self.sheet, state="readonly", width=22)
        self.sheet_box.pack(side="right", padx=6)
        self.sheet_box.bind("<<ComboboxSelected>>", lambda e: self.load_headers())
        ttk.Label(row2, text="الورقة:", font=FONT).pack(side="right")
        self.recent_box = ttk.Combobox(row2, state="readonly", width=40, justify="right")
        self.recent_box.pack(side="left", padx=6)
        self.recent_box.bind("<<ComboboxSelected>>", lambda e: self.open_path(self.recent_box.get()))
        ttk.Label(row2, text="الملفات الأخيرة:", font=FONT).pack(side="left")
        self.refresh_recent()

        body = ttk.Frame(self)
        body.pack(fill="both", expand=True, **pad)

        # ---- left: options
        left = ttk.LabelFrame(body, text="الإعدادات")
        left.pack(side="left", fill="y", padx=(0, 8))
        ttk.Label(left, text="ملف التصميم (CSS):", font=FONT).pack(anchor="e", padx=8, pady=(8, 0))
        ttk.Entry(left, textvariable=self.css, justify="right", width=26).pack(padx=8, pady=2)
        cb = ttk.Frame(left)
        cb.pack(fill="x", padx=8, pady=2)
        ttk.Button(cb, text="استعراض", width=9, command=self.pick_css).pack(side="right")
        ttk.Button(cb, text="تعديل", width=9, command=self.edit_css).pack(side="left")
        hr = ttk.Frame(left)
        hr.pack(fill="x", padx=8, pady=(8, 2))
        ttk.Label(hr, text="صف العناوين (0 = تلقائي):", font=FONT).pack(side="right")
        ttk.Spinbox(hr, from_=0, to=100, textvariable=self.header_row, width=4,
                    command=self.reload_if_loaded).pack(side="left")
        for text, var in (("إخفاء الحقول الفارغة", self.hide_empty),
                          ("صفحة واحدة لكل عامل (تصغير تلقائي)", self.one_page),
                          ("إضافة صفحة ملخص", self.summary),
                          ("إنشاء تقرير الفحص", self.check_report)):
            ttk.Checkbutton(left, text=text, variable=var).pack(anchor="e", padx=8, pady=2)
        ttk.Separator(left).pack(fill="x", pady=6)
        ttk.Button(left, text="حفظ كافتراضي", command=self.save_defaults).pack(fill="x", padx=8, pady=3)
        ttk.Button(left, text="معاينة أول ملف", command=self.preview).pack(fill="x", padx=8, pady=3)
        ttk.Button(left, text="إنشاء PDF", command=self.generate).pack(fill="x", padx=8, pady=3)
        self.open_btn = ttk.Button(left, text="فتح الملف", command=self.open_pdf, state="disabled")
        self.open_btn.pack(fill="x", padx=8, pady=3)
        self.report_btn = ttk.Button(left, text="فتح تقرير الفحص", command=self.open_report, state="disabled")
        self.report_btn.pack(fill="x", padx=8, pady=3)

        # ---- right: notebook
        nb = ttk.Notebook(body)
        nb.pack(side="right", fill="both", expand=True)
        self.build_groups_tab(nb)
        self.build_sort_tab(nb)
        self.build_privacy_tab(nb)
        self.build_check_tab(nb)

        self.progress = ttk.Progressbar(self, mode="determinate")
        self.progress.pack(fill="x", padx=8, pady=(4, 0))
        ttk.Label(self, textvariable=self.status, anchor="e", font=FONT, wraplength=1120).pack(
            fill="x", padx=8, pady=6)

    # ------------------------------------------------------------- tab 1
    def build_groups_tab(self, nb):
        tab = ttk.Frame(nb)
        nb.add(tab, text="المجموعات والحقول")
        pb = ttk.Frame(tab)
        pb.pack(fill="x", padx=4, pady=(6, 2))
        for text, cmd in (("استيراد…", self.import_layout), ("تصدير…", self.export_layout),
                          ("حذف القالب", self.delete_preset), ("حفظ كقالب…", self.save_preset)):
            ttk.Button(pb, text=text, command=cmd, width=12).pack(side="left", padx=2)
        self.preset_box = ttk.Combobox(pb, textvariable=self.preset_var, values=sorted(self.presets),
                                       state="readonly", width=28, justify="right")
        self.preset_box.pack(side="right", padx=4)
        self.preset_box.bind("<<ComboboxSelected>>", lambda e: self.use_preset())
        ttk.Label(pb, text="قالب التخطيط:", font=FONT).pack(side="right")

        rows = (
            (("▲ أعلى", lambda: self.move_step(-1)), ("▼ أسفل", lambda: self.move_step(1)),
             ("نقل إلى مجموعة…", self.move_to_group), ("إخفاء الحقل", self.hide_selected)),
            (("مجموعة جديدة", self.new_group), ("إعادة تسمية", self.rename_group),
             ("حذف المجموعة", self.delete_group), ("الترتيب الافتراضي", self.reset_layout)),
            (("أعمدة المجموعة…", self.set_columns), ("لون المجموعة…", self.set_color),
             ("إزالة اللون", self.clear_color), ("تسمية للطباعة…", self.set_label)),
        )
        for row in rows:
            bar = ttk.Frame(tab)
            bar.pack(fill="x", padx=4, pady=1)
            for text, cmd in row:
                ttk.Button(bar, text=text, command=cmd, width=19).pack(side="right", padx=2, pady=1)

        wrap = ttk.Frame(tab)
        wrap.pack(fill="both", expand=True, padx=4, pady=(4, 4))
        self.tree = ttk.Treeview(wrap, columns=("cols", "color", "label"), show="tree headings",
                                 selectmode="extended")
        sb = ttk.Scrollbar(wrap, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=sb.set)
        sb.pack(side="left", fill="y")
        self.tree.pack(side="right", fill="both", expand=True)
        self.tree.heading("#0", text="المجموعة / الحقل")
        self.tree.heading("cols", text="أعمدة")
        self.tree.heading("color", text="اللون")
        self.tree.heading("label", text="التسمية المطبوعة (اختياري)")
        self.tree.column("#0", anchor="e", stretch=True, width=330)
        self.tree.column("cols", anchor="center", width=60, stretch=False)
        self.tree.column("color", anchor="center", width=80, stretch=False)
        self.tree.column("label", anchor="e", width=210)
        self.tree.tag_configure("group", background="#eaf1f8", font=("Tahoma", 11, "bold"))
        self.tree.tag_configure("unused", background="#f1f1f1", foreground="#777777",
                                font=("Tahoma", 11, "bold"))
        self.tree.bind("<ButtonPress-1>", self.on_press)
        self.tree.bind("<ButtonRelease-1>", self.on_release)
        self.tree.bind("<Double-1>", lambda e: self.rename_group())

    # ------------------------------------------------------------- tab 2
    def build_sort_tab(self, nb):
        tab = ttk.Frame(nb)
        nb.add(tab, text="الفرز والتصفية والتقسيم")
        f = ttk.LabelFrame(tab, text="الفرز")
        f.pack(fill="x", padx=8, pady=8)
        for label, var, attr in (("ترتيب حسب:", self.sort1, "sort1_box"), ("ثم حسب:", self.sort2, "sort2_box")):
            r = ttk.Frame(f)
            r.pack(fill="x", padx=8, pady=3)
            ttk.Label(r, text=label, font=FONT, width=12, anchor="e").pack(side="right")
            box = ttk.Combobox(r, textvariable=var, width=45, justify="right")
            box.pack(side="right", padx=6)
            setattr(self, attr, box)
        ttk.Checkbutton(f, text="تنازلي", variable=self.sort_desc).pack(anchor="e", padx=8, pady=4)

        f = ttk.LabelFrame(tab, text="التصفية (تُطبَّق كل الشروط معاً)")
        f.pack(fill="both", expand=True, padx=8, pady=4)
        b = ttk.Frame(f)
        b.pack(fill="x", padx=4, pady=4)
        ttk.Button(b, text="إضافة شرط", command=self.add_filter).pack(side="right", padx=3)
        ttk.Button(b, text="حذف الشرط", command=self.del_filter).pack(side="right", padx=3)
        self.filter_tree = ttk.Treeview(f, columns=("op", "value"), show="tree headings", height=6)
        self.filter_tree.heading("#0", text="الحقل")
        self.filter_tree.heading("op", text="الشرط")
        self.filter_tree.heading("value", text="القيمة")
        self.filter_tree.column("#0", width=260, anchor="e")
        self.filter_tree.column("op", width=160, anchor="e")
        self.filter_tree.column("value", width=200, anchor="e")
        self.filter_tree.pack(fill="both", expand=True, padx=4, pady=(0, 4))
        self.draw_filters()

        f = ttk.LabelFrame(tab, text="التقسيم")
        f.pack(fill="x", padx=8, pady=8)
        r = ttk.Frame(f)
        r.pack(fill="x", padx=8, pady=6)
        ttk.Label(r, text="ملف PDF منفصل لكل قيمة في الحقل:", font=FONT).pack(side="right")
        self.split_box = ttk.Combobox(r, textvariable=self.split_by, width=40, justify="right")
        self.split_box.pack(side="right", padx=6)
        ttk.Label(f, text="(اتركه فارغاً لملف واحد. كل ملف له فهرسه الخاص)", font=FONT).pack(
            anchor="e", padx=8, pady=(0, 6))

    # ------------------------------------------------------------- tab 3
    def build_privacy_tab(self, nb):
        tab = ttk.Frame(nb)
        nb.add(tab, text="الخصوصية")
        f = ttk.LabelFrame(tab, text="حماية ملف PDF")
        f.pack(fill="x", padx=8, pady=8)
        r = ttk.Frame(f)
        r.pack(fill="x", padx=8, pady=6)
        ttk.Label(r, text="كلمة السر (فارغة = بدون حماية):", font=FONT).pack(side="right")
        ttk.Entry(r, textvariable=self.password, show="•", width=26).pack(side="right", padx=6)
        ttk.Checkbutton(f, text="منع نسخ النص", variable=self.no_copy).pack(anchor="e", padx=8)
        ttk.Checkbutton(f, text="منع الطباعة", variable=self.no_print).pack(anchor="e", padx=8, pady=(0, 4))
        ttk.Label(f, text="كلمة السر لا تُحفظ في settings.json — أدخلها في كل مرة. إن نسيتها لا يمكن استرجاعها.",
                  font=FONT, wraplength=520, justify="right").pack(anchor="e", padx=8, pady=(0, 6))

        f = ttk.LabelFrame(tab, text="إخفاء جزئي للقيم (قناع) — يُحفظ مع قالب التخطيط")
        f.pack(fill="both", expand=True, padx=8, pady=4)
        b = ttk.Frame(f)
        b.pack(fill="x", padx=4, pady=4)
        ttk.Button(b, text="إضافة حقل", command=self.add_mask).pack(side="right", padx=3)
        ttk.Button(b, text="حذف", command=self.del_mask).pack(side="right", padx=3)
        ttk.Label(b, text="رمز الإخفاء:", font=FONT).pack(side="right", padx=(12, 2))
        ttk.Entry(b, textvariable=self.mask_char, width=3, justify="center").pack(side="right")
        self.mask_tree = ttk.Treeview(f, columns=("keep",), show="tree headings", height=6)
        self.mask_tree.heading("#0", text="الحقل")
        self.mask_tree.heading("keep", text="عدد الخانات الأخيرة الظاهرة (0 = إخفاء كامل)")
        self.mask_tree.column("#0", width=280, anchor="e")
        self.mask_tree.column("keep", width=320, anchor="e")
        self.mask_tree.pack(fill="both", expand=True, padx=4, pady=(0, 4))
        self.draw_masks()

    # ------------------------------------------------------------- tab 4
    def build_check_tab(self, nb):
        tab = ttk.Frame(nb)
        nb.add(tab, text="الفحص والملخص")
        f = ttk.LabelFrame(tab, text="الحقول المطلوبة (يُقاس الاكتمال عليها فقط — اتركها فارغة لتعطيل ذلك)")
        f.pack(fill="both", expand=True, padx=8, pady=6)
        self.req_list = self.make_listbox(f, 7)

        f = ttk.LabelFrame(tab, text="مقارنة القيم بورقة القوائم")
        f.pack(fill="x", padx=8, pady=6)
        r = ttk.Frame(f)
        r.pack(fill="x", padx=8, pady=6)
        ttk.Checkbutton(r, text="فحص القيم", variable=self.check_lists).pack(side="right", padx=(0, 12))
        ttk.Entry(r, textvariable=self.lists_sheet, width=20, justify="right").pack(side="right", padx=6)
        ttk.Label(r, text="اسم ورقة القوائم:", font=FONT).pack(side="right")
        ttk.Label(f, text="يربط البرنامج عمود كل قائمة بالحقل المطابق تلقائياً، وما لا يُربط تضيفه في lists_map "
                          "(settings.json). الروابط المعتمدة تُذكر في تقرير الفحص.",
                  font=FONT, wraplength=620, justify="right").pack(anchor="e", padx=8, pady=(0, 6))

        f = ttk.LabelFrame(tab, text="حقول صفحة الملخص (اتركها فارغة = القسم والفئة والجنس ومثبت/عقد)")
        f.pack(fill="both", expand=True, padx=8, pady=6)
        self.sum_list = self.make_listbox(f, 6)

    def make_listbox(self, parent, height):
        wrap = ttk.Frame(parent)
        wrap.pack(fill="both", expand=True, padx=6, pady=6)
        lb = tk.Listbox(wrap, selectmode="multiple", exportselection=False, height=height,
                        font=("Tahoma", 11), justify="right")
        sb = ttk.Scrollbar(wrap, orient="vertical", command=lb.yview)
        lb.configure(yscrollcommand=sb.set)
        sb.pack(side="left", fill="y")
        lb.pack(side="right", fill="both", expand=True)
        return lb

    # ---------------------------------------------------------- file loading
    def refresh_recent(self):
        self.recent_box["values"] = mp.load_recent()

    def on_drop(self, event):
        for p in self.tk.splitlist(event.data):
            if os.path.splitext(p)[1].lower() in EXTS:
                self.open_path(p)
                return
        messagebox.showinfo("تنبيه", "النوع غير مدعوم. المدعوم: " + " ".join(EXTS))

    def pick_excel(self):
        path = filedialog.askopenfilename(
            filetypes=[("Excel / CSV", "*.xlsx *.xlsm *.xls *.csv *.tsv *.txt"), ("All", "*.*")])
        if path:
            self.open_path(path)

    def open_path(self, path):
        try:
            names = D.sheet_names(path)
        except Exception as e:
            messagebox.showerror("خطأ", f"تعذرت قراءة الملف:\n{e}")
            return
        self.excel.set(path)
        self.sheet_box["values"] = names
        if self.sheet.get() not in names:
            self.sheet.set(names[0])
        self.load_headers()
        mp.add_recent(path)
        self.refresh_recent()

    def load_cfg(self):
        return dict(self.cfg, sheet=self.sheet.get(), header_row=int(self.header_row.get() or 0))

    def reload_if_loaded(self):
        if self.excel.get():
            self.after(50, self.load_headers)

    def load_headers(self, use_default=False):
        try:
            info = mp.inspect_file(self.excel.get(), self.load_cfg())
        except Exception as e:
            messagebox.showerror("خطأ", f"تعذرت قراءة العناوين:\n{e}")
            return
        self.headers = [h for h in info["headers"]]
        lay = {} if use_default else {k: self.cfg.get(k) for k in mp.LAYOUT_KEYS}
        self.apply_layout(lay)
        self.refresh_header_lists()
        self.status.set(
            f"تم تحميل {len([h for h in self.headers if h != mp.NAME_COL])} حقلاً من الورقة «{info['sheet']}» "
            f"— صف العناوين {info['header_row']} ({'تلقائي' if info['header_auto'] else 'يدوي'})"
            + (f" — تمت مطابقة {len(info['notes'])} عنواناً" if info["notes"] else ""))

    def refresh_header_lists(self):
        vals = [""] + list(self.headers)
        for box in (self.sort1_box, self.sort2_box, self.split_box):
            box["values"] = vals
        for lb, saved in ((self.req_list, self.cfg.get("required") or []),
                          (self.sum_list, self.cfg.get("summary_fields") or [])):
            lb.delete(0, "end")
            for h in self.headers:
                if h != mp.NAME_COL:
                    lb.insert("end", h)
            for i, h in enumerate(lb.get(0, "end")):
                if h in saved:
                    lb.selection_set(i)

    # ---------------------------------------------------------------- tree
    def nid(self, kind):
        self._n += 1
        return f"{kind}{self._n}"

    def kind(self, iid):
        if iid == UNUSED:
            return "unused"
        return "group" if iid.startswith("g") else "field"

    def groups_ids(self):
        return [i for i in self.tree.get_children("") if i != UNUSED]

    def unused_index(self):
        return self.tree.index(UNUSED) if self.tree.exists(UNUSED) else "end"

    def add_group_node(self, title, columns=None, color=None, index=None):
        idx = index if index is not None else self.unused_index()
        iid = self.tree.insert("", idx, iid=self.nid("g"), text=title, open=True)
        self.gmeta[iid] = {"columns": columns, "color": color}
        self.refresh_row(iid)
        return iid

    def add_field_node(self, parent, header):
        iid = self.tree.insert(parent, "end", iid=self.nid("f"), text=header, tags=("field",))
        self.refresh_row(iid)
        return iid

    def refresh_row(self, iid):
        k = self.kind(iid)
        if k == "group":
            m = self.gmeta.get(iid, {})
            tags = ["group"]
            if m.get("color"):
                tag = "c" + m["color"].lstrip("#")
                tint = "#%02x%02x%02x" % mp.tint(tuple(int(m["color"].lstrip("#")[i:i + 2], 16) for i in (0, 2, 4)))
                self.tree.tag_configure(tag, background=tint, foreground=m["color"])
                tags = ["group", tag]
            self.tree.item(iid, values=(m.get("columns") or "—", m.get("color") or "", ""), tags=tags)
        elif k == "field":
            self.tree.item(iid, values=("", "", self.labels.get(self.tree.item(iid, "text"), "")))

    def fill_tree(self, groups, unused):
        self.tree.delete(*self.tree.get_children(""))
        self.gmeta.clear()
        for g in groups:
            gid = self.add_group_node(g["title"], g.get("columns"), g.get("color"))
            for c in g["fields"]:
                self.add_field_node(gid, c)
        u = self.tree.insert("", "end", iid=UNUSED, text=UNUSED_TITLE, tags=("unused",), open=True)
        for c in unused:
            self.add_field_node(u, c)

    def normalize_layout(self, lay):
        """layout dict -> ([{"title","fields","columns","color"}], unused) matched to the loaded headers"""
        hs = [h for h in self.headers if h != mp.NAME_COL]
        if not lay.get("groups"):
            groups, unused = mp.layout_for_editor(self.headers, {})
            return [{"title": t, "fields": c} for t, c in groups], unused
        hset, used, out = set(hs), set(), []
        for g in lay["groups"]:
            cols = [c for c in g.get("fields", []) if c in hset and c not in used]
            used.update(cols)
            out.append({"title": g.get("title", ""), "fields": cols,
                        "columns": g.get("columns"), "color": g.get("color")})
        hidden = [h for h in hs if h in set(lay.get("hidden") or []) and h not in used]
        new = [h for h in hs if h not in used and h not in hidden]
        if new:
            for g in out:
                if g["title"] == mp.OTHER_TITLE:
                    g["fields"] += new
                    break
            else:
                out.append({"title": mp.OTHER_TITLE, "fields": new, "columns": None, "color": None})
        return out, hidden

    def apply_layout(self, lay):
        groups, unused = self.normalize_layout(lay or {})
        self.labels = {k: v for k, v in (lay.get("labels") or {}).items() if v} if lay else {}
        self.masks = dict(lay.get("mask") or {}) if lay else {}
        if lay and "one_page" in lay:
            self.one_page.set(bool(lay["one_page"]))
        self.fill_tree(groups, unused)
        self.draw_masks()

    def collect_layout(self):
        groups, hidden = [], []
        for g in self.tree.get_children(""):
            fields = [self.tree.item(c, "text") for c in self.tree.get_children(g)]
            if g == UNUSED:
                hidden = fields
            else:
                m = self.gmeta.get(g, {})
                groups.append({"title": self.tree.item(g, "text"), "fields": fields,
                               "columns": m.get("columns"), "color": m.get("color")})
        return {"groups": groups, "hidden": hidden,
                "labels": {k: v for k, v in self.labels.items() if v and k in self.headers},
                "mask": dict(self.masks), "one_page": bool(self.one_page.get())}

    # ------------------------------------------------------------ editing
    def move_step(self, d):
        sel = [i for i in self.tree.selection() if self.kind(i) != "unused"]
        if not sel:
            return
        if any(self.kind(i) == "group" for i in sel):
            sel = [i for i in sel if self.kind(i) == "group"]
        for iid in (sel if d < 0 else list(reversed(sel))):
            parent = self.tree.parent(iid)
            idx = self.tree.index(iid)
            n = len(self.tree.get_children(parent))
            limit = n - 2 if (parent == "" and self.tree.exists(UNUSED)) else n - 1
            if 0 <= idx + d <= limit:
                self.tree.move(iid, parent, idx + d)
        self.tree.see(sel[0])

    def ask_group(self):
        groups = [(i, self.tree.item(i, "text")) for i in self.groups_ids()]
        if not groups:
            messagebox.showinfo("تنبيه", "أنشئ مجموعة أولاً")
            return None
        win = tk.Toplevel(self)
        win.title("اختر المجموعة")
        win.transient(self)
        lb = tk.Listbox(win, font=("Tahoma", 11), height=min(14, len(groups)), justify="right",
                        exportselection=False)
        for _, t in groups:
            lb.insert("end", t)
        lb.pack(padx=10, pady=10, fill="both", expand=True)
        res = {}

        def ok(_=None):
            if lb.curselection():
                res["id"] = groups[lb.curselection()[0]][0]
            win.destroy()
        lb.bind("<Double-1>", ok)
        ttk.Button(win, text="موافق", command=ok).pack(pady=(0, 10))
        win.grab_set()
        self.wait_window(win)
        return res.get("id")

    def move_to_group(self):
        fields = [i for i in self.tree.selection() if self.kind(i) == "field"]
        if not fields:
            messagebox.showinfo("تنبيه", "اختر حقلاً أو أكثر أولاً")
            return
        gid = self.ask_group()
        if gid:
            for f in fields:
                self.tree.move(f, gid, "end")

    def hide_selected(self):
        for f in [i for i in self.tree.selection() if self.kind(i) == "field"]:
            self.tree.move(f, UNUSED, "end")

    def new_group(self):
        fields = [i for i in self.tree.selection() if self.kind(i) == "field"]
        name = simpledialog.askstring("مجموعة جديدة", "اسم المجموعة:", parent=self)
        if name and name.strip():
            g = self.add_group_node(name.strip())
            for f in fields:
                self.tree.move(f, g, "end")
            self.tree.selection_set(g)
            self.tree.see(g)

    def selected_groups(self):
        return [i for i in self.tree.selection() if self.kind(i) == "group"]

    def rename_group(self):
        sel = self.selected_groups()
        if not sel:
            return
        old = self.tree.item(sel[0], "text")
        name = simpledialog.askstring("إعادة تسمية", "الاسم الجديد:", initialvalue=old, parent=self)
        if name and name.strip():
            self.tree.item(sel[0], text=name.strip())

    def delete_group(self):
        for g in self.selected_groups():
            for f in list(self.tree.get_children(g)):
                self.tree.move(f, UNUSED, "end")
            self.tree.delete(g)
            self.gmeta.pop(g, None)

    def reset_layout(self):
        if self.excel.get() and messagebox.askyesno("تأكيد", "العودة إلى المجموعات الافتراضية؟"):
            self.load_headers(use_default=True)

    def set_columns(self):
        sel = self.selected_groups()
        if not sel:
            messagebox.showinfo("تنبيه", "اختر مجموعة أولاً")
            return
        cur = self.gmeta[sel[0]].get("columns") or 0
        n = simpledialog.askinteger("أعمدة المجموعة", "عدد الأعمدة (0 = حسب الإعداد العام):",
                                    initialvalue=cur, minvalue=0, maxvalue=6, parent=self)
        if n is not None:
            for g in sel:
                self.gmeta[g]["columns"] = n or None
                self.refresh_row(g)

    def set_color(self):
        sel = self.selected_groups()
        if not sel:
            messagebox.showinfo("تنبيه", "اختر مجموعة أولاً")
            return
        _, hexcolor = colorchooser.askcolor(parent=self, title="لون المجموعة")
        if hexcolor:
            for g in sel:
                self.gmeta[g]["color"] = hexcolor
                self.refresh_row(g)

    def clear_color(self):
        for g in self.selected_groups():
            self.gmeta[g]["color"] = None
            self.refresh_row(g)

    def set_label(self):
        fields = [i for i in self.tree.selection() if self.kind(i) == "field"]
        if not fields:
            messagebox.showinfo("تنبيه", "اختر حقلاً أولاً")
            return
        header = self.tree.item(fields[0], "text")
        new = simpledialog.askstring("التسمية المطبوعة",
                                     f"الاسم الذي يظهر في الـ PDF بدل «{header}»\n(اتركه فارغاً لاستخدام الاسم الأصلي):",
                                     initialvalue=self.labels.get(header, ""), parent=self)
        if new is not None:
            if new.strip():
                self.labels[header] = new.strip()
            else:
                self.labels.pop(header, None)
            self.refresh_row(fields[0])

    # ------------------------------------------------------- drag & drop
    def on_press(self, e):
        iid = self.tree.identify_row(e.y)
        self.drag = (iid, e.x, e.y) if iid else None

    def on_release(self, e):
        if not self.drag:
            return
        src, x0, y0 = self.drag
        self.drag = None
        if abs(e.x - x0) + abs(e.y - y0) < 6:
            return
        tgt = self.tree.identify_row(e.y)
        if not tgt or tgt == src or self.kind(src) == "unused":
            return
        sel = list(self.tree.selection())
        items = sel if src in sel else [src]
        if self.kind(src) == "group":
            items = [i for i in items if self.kind(i) == "group"]
            if self.kind(tgt) == "field":
                tgt = self.tree.parent(tgt)
            idx = self.unused_index() if self.kind(tgt) == "unused" else self.tree.index(tgt)
            for g in items:
                if g != tgt:
                    self.tree.move(g, "", idx)
            return
        for f in [i for i in items if self.kind(i) == "field"]:
            if f == tgt:
                continue
            if self.kind(tgt) in ("group", "unused"):
                self.tree.move(f, tgt, "end")
            else:
                self.tree.move(f, self.tree.parent(tgt), self.tree.index(tgt))

    # ------------------------------------------------------------- presets
    def save_preset(self):
        name = simpledialog.askstring("حفظ قالب", "اسم القالب:", initialvalue=self.preset_var.get(), parent=self)
        if name and name.strip():
            self.presets[name.strip()] = self.collect_layout()
            self.preset_box["values"] = sorted(self.presets)
            self.preset_var.set(name.strip())
            self.status.set(f"تم حفظ القالب «{name.strip()}» — اضغط «حفظ كافتراضي» ليبقى بعد إغلاق البرنامج")

    def use_preset(self):
        lay = self.presets.get(self.preset_var.get())
        if lay and self.headers:
            self.apply_layout(lay)
            self.status.set(f"تم تطبيق القالب «{self.preset_var.get()}»")

    def delete_preset(self):
        name = self.preset_var.get()
        if name in self.presets and messagebox.askyesno("تأكيد", f"حذف القالب «{name}»؟"):
            self.presets.pop(name)
            self.preset_box["values"] = sorted(self.presets)
            self.preset_var.set("")

    def export_layout(self):
        if not self.tree.get_children(""):
            return
        path = filedialog.asksaveasfilename(defaultextension=".json", filetypes=[("Layout", "*.json")],
                                            initialfile=(self.preset_var.get() or "layout") + ".json")
        if path:
            data = {"version": 1, "name": self.preset_var.get(), "layout": self.collect_layout()}
            with open(path, "w", encoding="utf-8") as f:
                json.dump(data, f, ensure_ascii=False, indent=2)
            self.status.set(f"تم تصدير التخطيط إلى {path}")

    def import_layout(self):
        if not self.headers:
            messagebox.showinfo("تنبيه", "اختر ملف Excel أولاً")
            return
        path = filedialog.askopenfilename(filetypes=[("Layout", "*.json"), ("All", "*.*")])
        if not path:
            return
        try:
            lay = mp.read_layout_file(path)
        except Exception as e:
            messagebox.showerror("خطأ", f"ملف التخطيط غير صالح:\n{e}")
            return
        self.apply_layout(lay)
        name = os.path.splitext(os.path.basename(path))[0]
        if messagebox.askyesno("قالب", f"حفظ هذا التخطيط ضمن القوالب باسم «{name}»؟"):
            self.presets[name] = self.collect_layout()
            self.preset_box["values"] = sorted(self.presets)
            self.preset_var.set(name)
        self.status.set(f"تم استيراد التخطيط من {path}")

    # ------------------------------------------------------ sort / filter
    def draw_filters(self):
        self.filter_tree.delete(*self.filter_tree.get_children(""))
        for fl in self.filters:
            self.filter_tree.insert("", "end", text=fl["field"],
                                    values=(D.OPS.get(fl["op"], fl["op"]), fl.get("value", "")))

    def add_filter(self):
        if not self.headers:
            messagebox.showinfo("تنبيه", "اختر ملف Excel أولاً")
            return
        win = tk.Toplevel(self)
        win.title("شرط جديد")
        win.transient(self)
        field, op, val = tk.StringVar(), tk.StringVar(value=D.OPS["equals"]), tk.StringVar()
        for label, widget in (
            ("الحقل", ttk.Combobox(win, textvariable=field, values=self.headers, width=40, justify="right")),
            ("الشرط", ttk.Combobox(win, textvariable=op, values=list(D.OPS.values()), width=40,
                                   state="readonly", justify="right")),
            ("القيمة (للقائمة افصل بـ |)", ttk.Entry(win, textvariable=val, width=43, justify="right")),
        ):
            ttk.Label(win, text=label, font=FONT).pack(anchor="e", padx=10, pady=(8, 0))
            widget.pack(padx=10, pady=2)

        def ok():
            if field.get():
                key = next(k for k, v in D.OPS.items() if v == op.get())
                self.filters.append({"field": field.get(), "op": key, "value": val.get()})
                self.draw_filters()
            win.destroy()
        ttk.Button(win, text="موافق", command=ok).pack(pady=10)
        win.grab_set()

    def del_filter(self):
        for iid in self.filter_tree.selection():
            idx = self.filter_tree.index(iid)
            if 0 <= idx < len(self.filters):
                self.filters.pop(idx)
        self.draw_filters()

    # ------------------------------------------------------------ masks
    def draw_masks(self):
        self.mask_tree.delete(*self.mask_tree.get_children(""))
        for k, v in self.masks.items():
            self.mask_tree.insert("", "end", text=k, values=(v,))

    def add_mask(self):
        if not self.headers:
            messagebox.showinfo("تنبيه", "اختر ملف Excel أولاً")
            return
        win = tk.Toplevel(self)
        win.title("قناع جديد")
        win.transient(self)
        field, keep = tk.StringVar(), tk.IntVar(value=4)
        ttk.Label(win, text="الحقل", font=FONT).pack(anchor="e", padx=10, pady=(8, 0))
        ttk.Combobox(win, textvariable=field, values=self.headers, width=40, justify="right").pack(padx=10, pady=2)
        ttk.Label(win, text="عدد الخانات الأخيرة الظاهرة", font=FONT).pack(anchor="e", padx=10, pady=(8, 0))
        ttk.Spinbox(win, from_=0, to=20, textvariable=keep, width=6).pack(anchor="e", padx=10, pady=2)

        def ok():
            if field.get():
                self.masks[field.get()] = int(keep.get())
                self.draw_masks()
            win.destroy()
        ttk.Button(win, text="موافق", command=ok).pack(pady=10)
        win.grab_set()

    def del_mask(self):
        for iid in self.mask_tree.selection():
            self.masks.pop(self.mask_tree.item(iid, "text"), None)
        self.draw_masks()

    # ----------------------------------------------------------- settings
    def current_cfg(self):
        cfg = dict(self.cfg)
        lay = self.collect_layout() if self.tree.get_children("") else {}
        cfg.update(lay)
        cfg.update(
            css="" if os.path.abspath(self.css.get()) == str(mp.STYLE_FILE) else self.css.get(),
            hide_empty=bool(self.hide_empty.get()),
            sheet=self.sheet.get(),
            fields=[],
            header_row=int(self.header_row.get() or 0),
            check_report=bool(self.check_report.get()),
            one_page=bool(self.one_page.get()),
            summary=bool(self.summary.get()),
            summary_fields=[self.sum_list.get(i) for i in self.sum_list.curselection()],
            required=[self.req_list.get(i) for i in self.req_list.curselection()],
            check_lists=bool(self.check_lists.get()),
            lists_sheet=self.lists_sheet.get() or "خيارات",
            sort_by=[k for k in (self.sort1.get(), self.sort2.get()) if k],
            sort_desc=bool(self.sort_desc.get()),
            filters=list(self.filters),
            split_by=self.split_by.get(),
            mask=dict(self.masks),
            mask_char=self.mask_char.get() or "•",
            pdf_password=self.password.get(),
            pdf_no_copy=bool(self.no_copy.get()),
            pdf_no_print=bool(self.no_print.get()),
            presets=dict(self.presets),
            preset="",
            layout_file="",
        )
        return cfg

    def save_defaults(self):
        cfg = self.current_cfg()
        mp.save_settings(cfg)
        self.cfg = cfg
        self.status.set(f"تم حفظ الإعدادات والمجموعات والقوالب في {mp.SETTINGS_FILE}")

    def pick_css(self):
        path = filedialog.askopenfilename(filetypes=[("CSS", "*.css"), ("All", "*.*")])
        if path:
            self.css.set(path)

    def edit_css(self):
        path = self.css.get()
        if not os.path.exists(path):
            messagebox.showwarning("تنبيه", "ملف التصميم غير موجود")
            return
        self.open_file(path)
        self.status.set("عدّل الملف واحفظه ثم اضغط «إنشاء PDF» — يُقرأ التصميم عند كل إنشاء")

    @staticmethod
    def open_file(path):
        if sys.platform.startswith("win"):
            os.startfile(path)
        elif sys.platform == "darwin":
            os.system(f'open "{path}"')
        else:
            os.system(f'xdg-open "{path}"')

    # ----------------------------------------------------------- generate
    def start_job(self, out, cfg, preview=False):
        if self.busy:
            return
        self.busy = True
        self.progress["value"] = 0
        self.status.set("جارٍ إنشاء المعاينة..." if preview else "جارٍ إنشاء الملف...")
        self.config(cursor="watch")

        excel = self.excel.get()                 # read Tk variables here, not inside the thread

        def work():
            try:
                res = mp.run(excel, out, cfg, log=lambda m: None,
                             progress=lambda d, t: self.q.put(("p", d, t)))
                self.q.put(("done", res, preview, out))
            except Exception as e:
                self.q.put(("fail", str(e)))

        threading.Thread(target=work, daemon=True).start()

    def poll(self):
        try:
            while True:
                msg = self.q.get_nowait()
                if msg[0] == "p":
                    self.progress["maximum"] = max(1, msg[2])
                    self.progress["value"] = msg[1]
                elif msg[0] == "done":
                    self.done(msg[1], msg[2], msg[3])
                elif msg[0] == "fail":
                    self.fail(msg[1])
        except queue.Empty:
            pass
        self.after(100, self.poll)

    def need_file(self):
        if not self.excel.get():
            messagebox.showwarning("تنبيه", "اختر ملف Excel أولاً")
            return False
        groups = self.collect_layout()["groups"] if self.tree.get_children("") else []
        if not any(g["fields"] for g in groups):
            messagebox.showwarning("تنبيه", "لا توجد حقول في أي مجموعة")
            return False
        return True

    def generate(self):
        if not self.need_file():
            return
        out = filedialog.asksaveasfilename(
            defaultextension=".pdf", filetypes=[("PDF", "*.pdf")],
            initialfile=os.path.splitext(os.path.basename(self.excel.get()))[0] + "_profiles.pdf",
            initialdir=os.path.dirname(self.excel.get()))
        if out:
            self.start_job(out, self.current_cfg())

    def preview(self):
        if not self.need_file():
            return
        cfg = self.current_cfg()
        cfg.update(limit_rows=1, check_report=False, pdf_password="", split_by="")
        self.start_job(os.path.join(tempfile.gettempdir(), "worker_profile_preview.pdf"), cfg, preview=True)

    def done(self, res, preview, out):
        self.busy = False
        self.config(cursor="")
        self.progress["value"] = self.progress["maximum"]
        files = res["files"]
        if preview:
            self.status.set("تم إنشاء المعاينة (أول عامل بعد الفرز والتصفية) — جارٍ فتحها")
            if files:
                self.open_file(files[0])
            return
        self.last_pdf = files[0] if files else None
        self.open_btn.config(state="normal" if files else "disabled")
        self.report_path = res.get("report")
        self.report_btn.config(state="normal" if self.report_path else "disabled")
        n = sum(res["counts"].values()) if res.get("counts") else 0
        parts = []
        if files:
            parts.append(f"تم إنشاء {len(files)} ملف PDF" if len(files) > 1 else f"تم إنشاء الملف: {files[0]}")
        if self.report_path:
            parts.append(f"تقرير الفحص: {n} ملاحظة" + (" (راجعه)" if n else ""))
        self.status.set(" — ".join(parts) or "تم")

    def fail(self, msg):
        self.busy = False
        self.config(cursor="")
        self.status.set("فشل: " + msg)
        messagebox.showerror("خطأ", msg)

    def open_pdf(self):
        if self.last_pdf:
            self.open_file(self.last_pdf)

    def open_report(self):
        if self.report_path:
            self.open_file(self.report_path)


if __name__ == "__main__":
    App().mainloop()
