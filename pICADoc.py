#!/usr/bin/env python3
# -*- coding: utf-8 -*-

import os
import sqlite3
import datetime
import tempfile
import webbrowser
import html
import re
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import tkinter.font as tkfont

# اختياري: ttkbootstrap لتحسين الواجهة
USE_BOOTSTRAP = False
try:
    import ttkbootstrap as tb
    from ttkbootstrap.constants import *
    USE_BOOTSTRAP = True
except Exception:
    USE_BOOTSTRAP = False

# اختياري: pandas/openpyxl لدعم Excel
PANDAS_AVAILABLE = False
try:
    import pandas as pd
    PANDAS_AVAILABLE = True
except Exception:
    PANDAS_AVAILABLE = False

DB_FILENAME = "clinic.db"

# ----------------- إنشاء / ترحيل قاعدة البيانات -----------------
def create_db_and_migrate():
    conn = sqlite3.connect(DB_FILENAME)
    c = conn.cursor()
    # إنشاء الجداول الأساسية مع الأعمدة الجديدة: enroll_date في patients و notes في visits
    c.execute('''
        CREATE TABLE IF NOT EXISTS patients (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT,
            nickname TEXT,
            father TEXT,
            mother TEXT,
            birthplace TEXT,
            dob TEXT,
            birth_info TEXT,
            enroll_date TEXT,
            camp TEXT,
            battalion TEXT,
            chronic TEXT,
            allergies TEXT,
            previous_injuries TEXT,
            notes TEXT,
            needs_transfer INTEGER DEFAULT 0,
            created_at TEXT
        )
    ''')
    c.execute('''
        CREATE TABLE IF NOT EXISTS visits (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            patient_id INTEGER,
            visit_date TEXT,
            visit_time TEXT,
            complaint TEXT,
            treatment TEXT,
            meds TEXT,
            duration TEXT,
            notes TEXT,
            rest TEXT,
            doctor TEXT,
            created_at TEXT,
            FOREIGN KEY(patient_id) REFERENCES patients(id) ON DELETE CASCADE
        )
    ''')
    # ترحيل أعمدة إن لم تكن موجودة
    c.execute("PRAGMA table_info(visits)")
    vcols = [r[1] for r in c.fetchall()]
    # visit_time, doctor قد يكونان موجودين بالفعل
    if 'visit_time' not in vcols:
        try:
            c.execute("ALTER TABLE visits ADD COLUMN visit_time TEXT")
        except Exception:
            pass
    if 'doctor' not in vcols:
        try:
            c.execute("ALTER TABLE visits ADD COLUMN doctor TEXT")
        except Exception:
            pass
    # notes عمود جديد لنستخدمه بدل duration في الواجهة
    if 'notes' not in vcols:
        try:
            c.execute("ALTER TABLE visits ADD COLUMN notes TEXT")
        except Exception:
            pass
    # احتفظنا بـ meds/duration في DB لعدم فقدان البيانات القديمة، لكن الواجهة ستتجاهلها أو تستبدلها بالـ notes

    c.execute("PRAGMA table_info(patients)")
    pcols = [r[1] for r in c.fetchall()]
    if 'birth_info' not in pcols:
        try:
            c.execute("ALTER TABLE patients ADD COLUMN birth_info TEXT")
        except Exception:
            pass
    if 'previous_injuries' not in pcols:
        try:
            c.execute("ALTER TABLE patients ADD COLUMN previous_injuries TEXT")
        except Exception:
            pass
    if 'enroll_date' not in pcols:
        try:
            c.execute("ALTER TABLE patients ADD COLUMN enroll_date TEXT")
        except Exception:
            pass
    if 'needs_transfer' not in pcols:
        try:
            c.execute("ALTER TABLE patients ADD COLUMN needs_transfer INTEGER DEFAULT 0")
        except Exception:
            pass
    conn.commit()
    conn.close()

# ----------------- HoverButton المستخدم عند عدم وجود ttkbootstrap -----------------
class HoverButton(tk.Button):
    def __init__(self, master=None, **kw):
        width = kw.pop('width', None)
        bg = kw.pop('bg', '#0f1720')
        fg = kw.pop('fg', '#f8fafc')
        hoverbg = kw.pop('hoverbackground', '#06b6d4')
        activebg = kw.pop('activebackground', '#0891b2')
        super().__init__(master, bg=bg, fg=fg, activebackground=activebg, bd=0, relief='flat', **kw)
        if width:
            try:
                self.config(width=width)
            except Exception:
                pass
        self.hover_bg = hoverbg
        self.normal_bg = bg
        self.default_relief = self['relief']
        self.bind("<Enter>", self.on_enter)
        self.bind("<Leave>", self.on_leave)
        self.bind("<ButtonPress-1>", self.on_press)
        self.bind("<ButtonRelease-1>", self.on_release)

    def on_enter(self, e):
        self.configure(bg=self.hover_bg)

    def on_leave(self, e):
        self.configure(bg=self.normal_bg)

    def on_press(self, e):
        self.configure(relief='sunken')

    def on_release(self, e):
        self.configure(relief=self.default_relief)
        x, y = e.x, e.y
        if 0 <= x <= self.winfo_width() and 0 <= y <= self.winfo_height():
            self.configure(bg=self.hover_bg)
        else:
            self.configure(bg=self.normal_bg)

# ----------------- التطبيق الرئيسي -----------------
class ClinicApp:
    ROW_COLORS = ["#0b1220", "#081827", "#0f1727", "#08202a"]
    FOOTER_TEXT = "برمجة وتصميم محمد نجيب قلعه جي (أبو نجيب) إدلب ـ حاس 2026"

    def __init__(self, root):
        self.root = root
        self.root.title("برنامج طبية فرقة السلطان مراد")
        self.MAIN_W = 1200
        self.MAIN_H = 760
        self.root.geometry(f"{self.MAIN_W}x{self.MAIN_H}")
        self.root.minsize(1000, 700)

        self.conn = sqlite3.connect(DB_FILENAME, detect_types=sqlite3.PARSE_DECLTYPES | sqlite3.PARSE_COLNAMES)
        self.last_summary_html = ""  # يخزن آخر صفحة HTML للمحصلة
        self.setup_style()
        self.build_ui()
        self.footer_label.config(text=self.FOOTER_TEXT)
        self.load_filter_values()
        self.load_patients()

    def setup_style(self):
        if USE_BOOTSTRAP:
            self.tree_bg = "#0f1720"
            return
        s = ttk.Style(self.root)
        try:
            s.theme_use('clam')
        except Exception:
            pass
        bg = "#071226"
        widget_bg = "#0b1220"
        fg = "#e6eef6"
        heading_bg = "#0e1720"
        s.configure("TFrame", background=bg)
        s.configure("TLabel", background=bg, foreground=fg)
        s.configure("TEntry", fieldbackground=widget_bg, foreground=fg)
        s.configure("TButton", background=widget_bg, foreground=fg)
        s.configure("Treeview", background=widget_bg, fieldbackground=widget_bg, foreground=fg)
        s.configure("Treeview.Heading", background=heading_bg, foreground=fg)
        self.tree_bg = widget_bg
        self.font_normal = tkfont.nametofont("TkDefaultFont")
        self.font_normal.configure(size=10)

    def make_button(self, parent, text, command, style=None, width=None):
        if USE_BOOTSTRAP:
            bt = tb.Button(parent, text=text, command=command, bootstyle=(style or "secondary"))
            if width:
                try:
                    bt.config(width=width)
                except:
                    pass
            return bt
        else:
            return HoverButton(parent, text=text, command=command, width=width, bg="#0f1720", fg="#f8fafc",
                               hoverbackground="#06b6d4", activebackground="#0891b2")

    def build_ui(self):
        main = ttk.Frame(self.root, padding=8)
        main.pack(fill=tk.BOTH, expand=True)

        left = ttk.Frame(main)
        left.pack(side=tk.LEFT, fill=tk.Y, padx=(0, 8))

        ttk.Label(left, text="البحث عن العنصر").pack(anchor='w')
        self.var_search = tk.StringVar()
        ent_search = ttk.Entry(left, textvariable=self.var_search, width=30, justify='right')
        ent_search.pack(fill=tk.X, pady=4)
        ent_search.bind("<KeyRelease>", lambda e: self.load_patients())

        filt_frame = ttk.Frame(left)
        filt_frame.pack(fill=tk.X, pady=4)
        ttk.Label(filt_frame, text="المعسكر:").grid(row=0, column=0, sticky='w', padx=2)
        self.cb_camp = ttk.Combobox(filt_frame, state="readonly", values=[], width=18, justify='right')
        self.cb_camp.grid(row=0, column=1, sticky='we', padx=2)
        self.cb_camp.bind("<<ComboboxSelected>>", lambda e: self.load_patients())
        ttk.Label(filt_frame, text="الكتيبة:").grid(row=1, column=0, sticky='w', padx=2)
        self.cb_battalion = ttk.Combobox(filt_frame, state="readonly", values=[], width=18, justify='right')
        self.cb_battalion.grid(row=1, column=1, sticky='we', padx=2)
        self.cb_battalion.bind("<<ComboboxSelected>>", lambda e: self.load_patients())

        # شجرة المرضى
        cols = ("name_full", "camp", "battalion")
        self.tree_patients = ttk.Treeview(left, columns=cols, show="headings", selectmode="browse", height=26)
        self.tree_patients.heading("name_full", text="الاسم والكنية")
        self.tree_patients.heading("camp", text="المعسكر")
        self.tree_patients.heading("battalion", text="الكتيبة")
        self.tree_patients.column("name_full", width=260, anchor='e', stretch=False, minwidth=180)
        self.tree_patients.column("camp", width=120, anchor='center', stretch=False, minwidth=100)
        self.tree_patients.column("battalion", width=120, anchor='center', stretch=False, minwidth=100)
        self.tree_patients.pack(fill=tk.BOTH, expand=True, pady=6)
        self.tree_patients.bind("<<TreeviewSelect>>", lambda e: self.on_patient_select())

        btn_frame = ttk.Frame(left)
        btn_frame.pack(fill=tk.X, pady=6)
        self.make_button(btn_frame, "➕ إضافة عنصر", self.add_patient_dialog, style="success", width=16).pack(side=tk.LEFT, padx=4, fill=tk.X, expand=True)
        self.make_button(btn_frame, "✏️ تعديل عنصر", self.edit_patient_dialog, style="warning", width=16).pack(side=tk.LEFT, padx=4, fill=tk.X, expand=True)
        self.make_button(btn_frame, "🗑️ حذف عنصر", self.delete_selected_patient, style="danger", width=16).pack(side=tk.LEFT, padx=4, fill=tk.X, expand=True)

        right = ttk.Frame(main)
        right.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True)

        header_frame = ttk.Frame(right)
        header_frame.pack(fill=tk.X)
        self.lbl_header = ttk.Label(header_frame, text="اختر عنصراً من جدول الأسماء", font=("Segoe UI", 14, "bold"), anchor='e')
        self.lbl_header.pack(side=tk.RIGHT, fill=tk.X, expand=True)
        self.make_button(header_frame, "🖨️ طباعة صفحة العنصر", self.print_patient_page, style="primary", width=28).pack(side=tk.LEFT, padx=6)

        self.notebook = ttk.Notebook(right)
        self.notebook.pack(fill=tk.BOTH, expand=True, pady=8)

        self.tab_personal = ttk.Frame(self.notebook, padding=10)
        self.notebook.add(self.tab_personal, text="البيانات الشخصية 🧾")
        self.build_personal_tab(self.tab_personal)

        self.tab_medical = ttk.Frame(self.notebook, padding=10)
        self.notebook.add(self.tab_medical, text="السجل الطبي 🩺")
        self.build_medical_tab(self.tab_medical)

        self.tab_visits = ttk.Frame(self.notebook, padding=10)
        self.notebook.add(self.tab_visits, text="مراجعات الطبية 🩹")
        self.build_visits_tab(self.tab_visits)

        # Footer
        footer = ttk.Frame(self.root)
        footer.pack(fill=tk.X, side=tk.BOTTOM)
        bold_font = ("Segoe UI", 9, "bold")
        self.footer_label = ttk.Label(footer, text="", anchor='e', font=bold_font)
        self.footer_label.pack(side=tk.RIGHT, fill=tk.X, expand=True, padx=(0, 20), pady=6)

    # ----------------- تبويبات البناء -----------------
    def build_personal_tab(self, parent):
        frm = ttk.Frame(parent)
        frm.pack(fill=tk.BOTH, expand=True)
        labels = [
            ("الاسم والكنية:", "name_full"),
            ("اسم الأب:", "father"),
            ("اسم الأم:", "mother"),
            ("مكان وتاريخ الولادة:", "birth_info"),
            ("تاريخ الالتحاق:", "enroll_date"),
            ("المعسكر:", "camp"),
            ("الكتيبة:", "battalion")
        ]
        self.personal_vars = {}
        r = 0
        for label_text, key in labels:
            ttk.Label(frm, text=label_text).grid(row=r, column=0, sticky='e', padx=6, pady=6)
            sv = tk.StringVar()
            ttk.Entry(frm, textvariable=sv, justify='right').grid(row=r, column=1, sticky='we', padx=6, pady=6)
            frm.columnconfigure(1, weight=1)
            self.personal_vars[key] = sv
            r += 1

        # تم إزالة مربع "يستوجب الترحيل طبياً" من صفحة البيانات الشخصية حسب المطلوب

        # أزرار استيراد/تصدير إكسل تحت بيانات الشخصية
        io_frame = ttk.Frame(frm)
        io_frame.grid(row=r, column=1, sticky='e', pady=8)
        self.make_button(io_frame, "استيراد من إكسل", self.import_from_excel, style="success", width=14).pack(side=tk.LEFT, padx=6)
        self.make_button(io_frame, "تصدير إلى إكسل", self.export_to_excel, style="success", width=14).pack(side=tk.LEFT, padx=6)

    def build_medical_tab(self, parent):
        frm = ttk.Frame(parent)
        frm.pack(fill=tk.BOTH, expand=True)
        ttk.Label(frm, text="الأمراض المزمنة:", anchor='e').grid(row=0, column=0, sticky='ne', padx=6, pady=6)
        self.txt_chronic = tk.Text(frm, height=4, wrap='word'); self.style_text(self.txt_chronic); self.txt_chronic.grid(row=0, column=1, sticky='we', padx=6, pady=6)
        ttk.Label(frm, text="الحساسية الدوائية:", anchor='e').grid(row=1, column=0, sticky='ne', padx=6, pady=6)
        self.txt_allergy = tk.Text(frm, height=3, wrap='word'); self.style_text(self.txt_allergy); self.txt_allergy.grid(row=1, column=1, sticky='we', padx=6, pady=6)
        ttk.Label(frm, text="سوابق جراحية ومرضية وإصابات:", anchor='e').grid(row=2, column=0, sticky='ne', padx=6, pady=6)
        self.txt_prev_inj = tk.Text(frm, height=3, wrap='word'); self.style_text(self.txt_prev_inj); self.txt_prev_inj.grid(row=2, column=1, sticky='we', padx=6, pady=6)
        ttk.Label(frm, text="ملاحظات عامة:", anchor='e').grid(row=3, column=0, sticky='ne', padx=6, pady=6)
        self.txt_notes = tk.Text(frm, height=4, wrap='word'); self.style_text(self.txt_notes); self.txt_notes.grid(row=3, column=1, sticky='we', padx=6, pady=6)
        frm.columnconfigure(1, weight=1)

        # تحت حقل "ملاحظات عامة" نعرض حالة "يستوجب الترحيل طبياً" كنص فقط (نعم/لا)
        # هذه العلامة للعرض فقط ولا يمكن تغييرها من هذا التاب؛ التغيير مسموح فقط في نافذة تعديل العنصر.
        self.var_needs_transfer = tk.IntVar(value=0)
        self.lbl_needs_transfer = ttk.Label(frm, text="", anchor='w')
        self.lbl_needs_transfer.grid(row=4, column=0, sticky='w', padx=6, pady=(4, 8))

        io_frame = ttk.Frame(frm)
        io_frame.grid(row=8, column=1, sticky='e', pady=8)
        # الأزرار أُزيلت من هنا لأننا أضفناها في تبويب البيانات الشخصية

        # حقل بحث داخل السجل الطبي وزر البحث/مسح
        search_frame = ttk.Frame(frm)
        search_frame.grid(row=8, column=1, sticky='e', pady=6)
        self.var_med_search = tk.StringVar()
        ent_med_search = ttk.Entry(search_frame, textvariable=self.var_med_search, width=30, justify='right')
        ent_med_search.pack(side=tk.LEFT, padx=(0, 6))

        # خيار تضمين حالة "يستوجب الترحيل" في البحث: يظهر في صفحة السجل الطبي ويعمل كفلتر
        self.var_search_needs_transfer = tk.IntVar(value=0)
        chk_search_transfer = ttk.Checkbutton(search_frame, text="فقط من يستوجب الترحيل طبياً", variable=self.var_search_needs_transfer)
        chk_search_transfer.pack(side=tk.LEFT, padx=(0, 8))

        self.make_button(search_frame, "🔍 بحث بالسجل الطبي", self.search_medical_records, style="light", width=25).pack(side=tk.LEFT, padx=4)
        self.make_button(search_frame, "العودة لجدول أسماء العناصر", self.clear_medical_search, style="warning", width=25).pack(side=tk.LEFT, padx=5)

        for txt in (self.txt_chronic, self.txt_allergy, self.txt_prev_inj, self.txt_notes):
            self._bind_text_default_behavior(txt)

        # تأكد من تحديث الملصق عند تغيير المتغير (يُغيّر فقط عبر load_patient أو عند حفظ التعديل)
        self.var_needs_transfer.trace_add('write', lambda *a: self._update_needs_label())

    def _update_needs_label(self):
        try:
            val = int(self.var_needs_transfer.get() or 0)
        except Exception:
            val = 0
        text = "نعم" if val else "لا"
        try:
            self.lbl_needs_transfer.config(text=f"  {text}   يستوجب الترحيل طبياً")
        except Exception:
            pass

    def build_visits_tab(self, parent):
        top = ttk.Frame(parent)
        top.pack(fill=tk.BOTH, expand=True)
        # تم استبدال حقل 'مدة العلاج المقترحة' بـ 'ملاحظات' وحذف 'الأدوية المقترحة'
        self.display_cols = ("visit_date", "visit_time", "complaint", "treatment", "notes", "rest", "doctor")
        headings = {"visit_date": "التاريخ", "visit_time": "التوقيت", "complaint": "الشكوى الطبية", "treatment": "العلاج",
                    "notes": "ملاحظات", "rest": "مدة الاستراحة", "doctor": "الطبيب المناوب"}
        container = ttk.Frame(top)
        container.pack(fill=tk.BOTH, expand=True)
        self.grid_canvas = tk.Canvas(container, highlightthickness=0, bg=self.tree_bg)
        self.grid_canvas.place(relx=0, rely=0, relwidth=1, relheight=1)
        self.tree_visits = ttk.Treeview(container, columns=self.display_cols, show="headings")
        for col in self.display_cols:
            self.tree_visits.heading(col, text=headings[col])
            self.tree_visits.column(col, anchor='e', width=140, stretch=False, minwidth=80)
        self.tree_visits.column("visit_date", width=100, anchor='center', stretch=False)
        self.tree_visits.column("visit_time", width=80, anchor='center', stretch=False)
        self.tree_visits.place(relx=0, rely=0, relwidth=1, relheight=1)
        self.tree_visits.lift()
        self.tree_visits.bind("<Configure>", lambda e: self.redraw_grid())
        self.tree_visits.bind("<ButtonRelease-1>", lambda e: self._enforce_column_widths())

        btns = ttk.Frame(top)
        btns.pack(fill=tk.X, pady=6)
        self.make_button(btns, "➕ إضافة مراجعة", self.add_visit_dialog, style="success", width=14).pack(side=tk.LEFT, padx=4)
        self.make_button(btns, "✏️ تحرير مراجعة", self.edit_visit_dialog, style="warning", width=14).pack(side=tk.LEFT, padx=4)
        self.make_button(btns, "🗑️حذف مراجعة", self.delete_visit, style="danger", width=16).pack(side=tk.LEFT, padx=4)
        self.make_button(btns, "📋 عرض كامل مراجعات العنصر", self.show_all_visits_window, style="info", width=26).pack(side=tk.RIGHT, padx=4)
        self.make_button(btns, "📊 محصلة المراجعات", self.show_summary_dialog, style="secondary", width=18).pack(side=tk.RIGHT, padx=8)

    # ----------------- مساعدة القيم الافتراضية وسلوك Text -----------------
    def style_text(self, txt):
        if USE_BOOTSTRAP:
            return
        txt.configure(background="#071226", foreground="#e6eef6", insertbackground="#ffffff")

    def _display_default(self, s):
        return s if s and str(s).strip() else "لا يوجد"

    def _normalize_for_save(self, s):
        if s is None:
            return ""
        st = str(s).strip()
        if st == "" or st == "لا يوجد":
            return ""
        return st

    def _bind_text_default_behavior(self, text_widget):
        def on_focus_in(e):
            cur = text_widget.get("1.0", "end-1c")
            if cur.strip() == "لا يوجد":
                text_widget.delete("1.0", tk.END)

        def on_focus_out(e):
            cur = text_widget.get("1.0", "end-1c")
            if not cur.strip():
                text_widget.delete("1.0", tk.END)
                text_widget.insert("1.0", "لا يوجد")

        def on_tab(e):
            # التنقل لعنصر الواجهة التالي عند الضغط على Tab بدلاً من إدخال مسافة التبويب
            try:
                e.widget.tk_focusNext().focus_set()
            except Exception:
                pass
            return "break"

        def on_shift_tab(e):
            try:
                e.widget.tk_focusPrev().focus_set()
            except Exception:
                pass
            return "break"

        text_widget.bind("<FocusIn>", on_focus_in)
        text_widget.bind("<FocusOut>", on_focus_out)
        # التعامل مع Tab و Shift-Tab للتنقل بين الحقول
        text_widget.bind("<Tab>", on_tab)
        text_widget.bind("<ISO_Left_Tab>", on_shift_tab)
        text_widget.bind("<Shift-Tab>", on_shift_tab)

    # ----------------- تقسيم الاسم والكنية للمساعدة -----------------
    def _split_name_and_nickname(self, combined: str):
        if not combined:
            return ("", "")
        s = combined.strip()
        for sep in ['|', '-', '(']:
            if sep in s:
                if sep == '(':
                    idx = s.find('(')
                    name = s[:idx].strip()
                    nick = s[idx + 1:].strip()
                    if nick.endswith(')'):
                        nick = nick[:-1].strip()
                    return (name, nick)
                else:
                    parts = s.split(sep, 1)
                    return (parts[0].strip(), parts[1].strip())
        return (s, "")

    # ----------------- تحميل الفلاتر وقائمة المرضى -----------------
    def load_filter_values(self):
        c = self.conn.cursor()
        c.execute("SELECT DISTINCT camp FROM patients WHERE camp IS NOT NULL AND camp<>''")
        camps = [r[0] for r in c.fetchall()]
        c.execute("SELECT DISTINCT battalion FROM patients WHERE battalion IS NOT NULL AND battalion<>''")
        bats = [r[0] for r in c.fetchall()]
        camps_sorted = sorted([x for x in camps if x])
        bats_sorted = sorted([x for x in bats if x])
        # combobox values يجب أن تكون قائمة (tkinter قد يعيد tuple)
        self.cb_camp['values'] = list([""] + camps_sorted)
        self.cb_battalion['values'] = list([""] + bats_sorted)

    def load_patients(self):
        q = self.var_search.get().strip()
        camp_filter = self.cb_camp.get().strip()
        bat_filter = self.cb_battalion.get().strip()
        c = self.conn.cursor()
        sql = "SELECT id, name, nickname, birth_info, birthplace, dob, camp, battalion FROM patients WHERE 1=1"
        params = []
        if q:
            like = f"%{q}%"
            sql += " AND (name LIKE ? OR father LIKE ? OR nickname LIKE ? OR mother LIKE ?)"
            params += [like, like, like, like]
        if camp_filter:
            sql += " AND camp = ?"; params.append(camp_filter)
        if bat_filter:
            sql += " AND battalion = ?"; params.append(bat_filter)
        sql += " ORDER BY id DESC"
        c.execute(sql, params)
        rows = c.fetchall()
        for it in self.tree_patients.get_children():
            self.tree_patients.delete(it)
        for r in rows:
            pid, name, nick, birth_info, birthplace, dob, camp, battalion = r
            name_full = f"{name} | {nick}" if nick else (name or "")
            self.tree_patients.insert("", tk.END, iid=str(pid), values=(name_full, camp or "", battalion or ""))

    def on_patient_select(self):
        sel = self.tree_patients.selection()
        if not sel:
            return
        pid = int(sel[0])
        self.load_patient(pid)

    def load_patient(self, pid):
        c = self.conn.cursor()
        c.execute("SELECT * FROM patients WHERE id=?", (pid,))
        row = c.fetchone()
        if not row:
            messagebox.showerror("خطأ", "لم يتم العثور على العنصر.")
            return
        cols = [d[0] for d in c.description]
        data = dict(zip(cols, row))
        self.current_patient_id = data['id']
        name = data.get('name') or ""
        nick = data.get('nickname') or ""
        combined_name = f"{name} | {nick}" if nick else name
        self.lbl_header.config(text=f"العنصر: {combined_name} (#{self.current_patient_id})", anchor='e')
        self.personal_vars['name_full'].set(combined_name)
        self.personal_vars['father'].set(data.get('father') or "")
        self.personal_vars['mother'].set(data.get('mother') or "")
        birth_info = data.get('birth_info')
        if not birth_info:
            bp = data.get('birthplace') or ""
            db = data.get('dob') or ""
            birth_info = f"{bp} | {db}" if bp and db else (bp or db)
        self.personal_vars['birth_info'].set(birth_info or "")
        # ملء تاريخ الالتحاق إذا موجود (نضمن أنه تاريخ فقط)
        enroll_val = data.get('enroll_date') or ""
        if enroll_val:
            # خذ الجزء الخاص بالتاريخ فقط (YYYY-MM-DD) إن وُجد وقت
            try:
                dt = datetime.datetime.fromisoformat(enroll_val)
                enroll_val = dt.date().isoformat()
            except Exception:
                enroll_val = str(enroll_val).split("T")[0].split(" ")[0]
        self.personal_vars['enroll_date'].set(enroll_val or "")
        self.personal_vars['camp'].set(data.get('camp') or "")
        self.personal_vars['battalion'].set(data.get('battalion') or "")
        # ضبط متغير الترحيل الطبي وتحديث الملصق في تاب السجل الطبي (عرض فقط)
        needs = int(data.get('needs_transfer') or 0)
        try:
            self.var_needs_transfer.set(needs)
            self._update_needs_label()
        except Exception:
            pass
        # 填充 medical texts with default "لا يوجد"
        for txt_field, db_key in ((self.txt_chronic, 'chronic'), (self.txt_allergy, 'allergies'),
                                  (self.txt_prev_inj, 'previous_injuries'), (self.txt_notes, 'notes')):
            txt_field.delete("1.0", tk.END)
            val = data.get(db_key) or ""
            if not val.strip():
                txt_field.insert("1.0", "لا يوجد")
            else:
                txt_field.insert("1.0", val)
        self.load_visits_for_patient(pid)
        self.load_filter_values()

    # ----------------- إضافة / تعديل / حذف المرضى -----------------
    def add_patient_dialog(self):
        dlg = self._open_dialog_sized("إضافة عنصر جديد", w_ratio=0.7, h_ratio=0.72)
        frm = ttk.Frame(dlg, padding=12); frm.pack(fill=tk.BOTH, expand=True)
        entries = {}
        fields = [
            ("الاسم والكنية:", "name_full"),
            ("اسم الأب:", "father"),
            ("اسم الأم:", "mother"),
            ("مكان وتاريخ الولادة:", "birth_info"),
            ("تاريخ الالتحاق:", "enroll_date"),
            ("المعسكر:", "camp"),
            ("الكتيبة:", "battalion")
        ]
        r = 0
        for label, key in fields:
            ttk.Label(frm, text=label).grid(row=r, column=0, sticky='w', pady=6)
            sv = tk.StringVar()
            ttk.Entry(frm, textvariable=sv, justify='right').grid(row=r, column=1, sticky='we', padx=6, pady=6)
            entries[key] = sv
            frm.columnconfigure(1, weight=1)
            r += 1
        # مربع اختيار الترحيل الطبي (محلي لعملية الإنشاء)
        ttk.Label(frm, text="").grid(row=r, column=0, sticky='w', pady=6)
        new_needs_var = tk.IntVar(value=0)
        chk_new = ttk.Checkbutton(frm, text="يستوجب الترحيل طبياً", variable=new_needs_var)
        chk_new.grid(row=r, column=1, sticky='w', padx=6, pady=6)
        r += 1

        ttk.Label(frm, text="الأمراض المزمنة:").grid(row=r, column=0, sticky='nw', pady=6)
        txt_ch = tk.Text(frm, height=3); self.style_text(txt_ch); txt_ch.grid(row=r, column=1, sticky='we', pady=6); r += 1
        ttk.Label(frm, text="الحساسية الدوائية:").grid(row=r, column=0, sticky='nw', pady=6)
        txt_al = tk.Text(frm, height=2); self.style_text(txt_al); txt_al.grid(row=r, column=1, sticky='we', pady=6); r += 1
        ttk.Label(frm, text="سوابق جراحية ومرضية وإصابات:").grid(row=r, column=0, sticky='nw', pady=6)
        txt_pr = tk.Text(frm, height=2); self.style_text(txt_pr); txt_pr.grid(row=r, column=1, sticky='we', pady=6); r += 1
        ttk.Label(frm, text="ملاحظات:").grid(row=r, column=0, sticky='nw', pady=6)
        txt_no = tk.Text(frm, height=3); self.style_text(txt_no); txt_no.grid(row=r, column=1, sticky='we', pady=6); r += 1

        for t in (txt_ch, txt_al, txt_pr, txt_no):
            self._bind_text_default_behavior(t)
            t.insert("1.0", "لا يوجد")

        btns = ttk.Frame(frm); btns.grid(row=r, column=1, sticky='e', pady=8)

        def sanitize_date_only(s):
            s = (s or "").strip()
            if not s:
                return ""
            try:
                # حاول تحويل ISO أو datetime واحتفظ باليوم فقط
                dt = datetime.datetime.fromisoformat(s)
                return dt.date().isoformat()
            except Exception:
                return s.split("T")[0].split(" ")[0]

        def do_create():
            combined = entries['name_full'].get().strip()
            name, nick = self._split_name_and_nickname(combined)
            father = entries['father'].get().strip()
            mother = entries['mother'].get().strip()
            birth_info = entries['birth_info'].get().strip()
            enroll_date = sanitize_date_only(entries['enroll_date'].get().strip())
            camp = entries['camp'].get().strip()
            battalion = entries['battalion'].get().strip()
            chronic = self._normalize_for_save(txt_ch.get("1.0", tk.END))
            allergies = self._normalize_for_save(txt_al.get("1.0", tk.END))
            prev_inj = self._normalize_for_save(txt_pr.get("1.0", tk.END))
            notes = self._normalize_for_save(txt_no.get("1.0", tk.END))
            needs_transfer = int(new_needs_var.get() or 0)
            created_at = datetime.datetime.utcnow().isoformat()
            c = self.conn.cursor()
            c.execute("""
                INSERT INTO patients (name,nickname,father,mother,birth_info,enroll_date,camp,battalion,chronic,allergies,previous_injuries,notes,needs_transfer,created_at)
                VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?)
            """, (name, nick, father, mother, birth_info, enroll_date, camp, battalion, chronic, allergies, prev_inj, notes, needs_transfer, created_at))
            self.conn.commit()
            messagebox.showinfo("نجاح", "تم إضافة العنصر.")
            dlg.grab_release(); dlg.destroy()
            self.load_filter_values()
            self.load_patients()

        self.make_button(btns, "إنشاء", do_create, style="success", width=12).pack(side=tk.LEFT, padx=6)
        self.make_button(btns, "إلغاء", lambda: (dlg.grab_release(), dlg.destroy()), style="secondary", width=12).pack(side=tk.LEFT, padx=6)

    def edit_patient_dialog(self):
        sel = self.tree_patients.selection()
        if not sel:
            messagebox.showwarning("تنبيه", "اختر عنصرًا أولاً للتعديل.")
            return
        pid = int(sel[0])
        c = self.conn.cursor()
        c.execute("SELECT name,nickname,father,mother,birth_info,birthplace,dob,enroll_date,camp,battalion,chronic,allergies,previous_injuries,notes,needs_transfer FROM patients WHERE id=?", (pid,))
        row = c.fetchone()
        if not row:
            messagebox.showerror("خطأ", "المريض غير موجود.")
            return
        name, nickname, father, mother, birth_info, birthplace, dob, enroll_date, camp, battalion, chronic, allergies, prev_inj, notes, needs_transfer = row
        if not birth_info:
            combined_birth = ""
            if birthplace:
                combined_birth = birthplace
            if dob:
                combined_birth = f"{combined_birth} | {dob}" if combined_birth else dob
        else:
            combined_birth = birth_info
        combined_name = f"{name} | {nickname}" if nickname else name
        dlg = self._open_dialog_sized("تعديل بيانات العنصر", w_ratio=0.72, h_ratio=0.72)
        frm = ttk.Frame(dlg, padding=12); frm.pack(fill=tk.BOTH, expand=True)
        entries = {}
        # ضبط enroll_date ليعرض التاريخ فقط
        enroll_display = ""
        if enroll_date:
            try:
                dt = datetime.datetime.fromisoformat(enroll_date)
                enroll_display = dt.date().isoformat()
            except Exception:
                enroll_display = str(enroll_date).split("T")[0].split(" ")[0]
        fields = [
            ("الاسم والكنية:", "name_full", combined_name),
            ("اسم الأب:", "father", father),
            ("اسم الأم:", "mother", mother),
            ("مكان وتاريخ الولادة:", "birth_info", combined_birth),
            ("تاريخ الالتحاق:", "enroll_date", enroll_display),
            ("المعسكر:", "camp", camp),
            ("الكتيبة:", "battalion", battalion)
        ]
        r = 0
        for label, key, val in fields:
            ttk.Label(frm, text=label).grid(row=r, column=0, sticky='w', pady=6)
            sv = tk.StringVar(value=val or "")
            ttk.Entry(frm, textvariable=sv, justify='right').grid(row=r, column=1, sticky='we', padx=6, pady=6)
            entries[key] = sv
            frm.columnconfigure(1, weight=1)
            r += 1

        # مربع اختيار الترحيل الطبي (محلي لنافذة التعديل) - هنا يسمح بتغيير الحالة
        ttk.Label(frm, text="").grid(row=r, column=0, sticky='w', pady=6)
        edit_needs_var = tk.IntVar(value=int(needs_transfer or 0))
        chk_edit = ttk.Checkbutton(frm, text="يستوجب الترحيل طبياً", variable=edit_needs_var)
        chk_edit.grid(row=r, column=1, sticky='w', padx=6, pady=6)
        r += 1

        ttk.Label(frm, text="الأمراض المزمنة:").grid(row=r, column=0, sticky='nw', pady=6)
        txt_ch = tk.Text(frm, height=3); self.style_text(txt_ch); txt_ch.grid(row=r, column=1, sticky='we', pady=6); txt_ch.insert(tk.END, chronic or ""); r += 1
        ttk.Label(frm, text="الحساسية الدوائية:").grid(row=r, column=0, sticky='nw', pady=6)
        txt_al = tk.Text(frm, height=2); self.style_text(txt_al); txt_al.grid(row=r, column=1, sticky='we', pady=6); txt_al.insert(tk.END, allergies or ""); r += 1
        ttk.Label(frm, text="سوابق جراحية ومرضية وإصابات:").grid(row=r, column=0, sticky='nw', pady=6)
        txt_pr = tk.Text(frm, height=2); self.style_text(txt_pr); txt_pr.grid(row=r, column=1, sticky='we', pady=6); txt_pr.insert(tk.END, prev_inj or ""); r += 1
        ttk.Label(frm, text="ملاحظات:").grid(row=r, column=0, sticky='nw', pady=6)
        txt_no = tk.Text(frm, height=3); self.style_text(txt_no); txt_no.grid(row=r, column=1, sticky='we', pady=6); txt_no.insert(tk.END, notes or ""); r += 1

        for t in (txt_ch, txt_al, txt_pr, txt_no):
            self._bind_text_default_behavior(t)
            cur = t.get("1.0", "end-1c")
            if not cur.strip():
                t.delete("1.0", tk.END)
                t.insert("1.0", "لا يوجد")

        btns = ttk.Frame(frm); btns.grid(row=r, column=1, sticky='e', pady=8)

        def sanitize_date_only(s):
            s = (s or "").strip()
            if not s:
                return ""
            try:
                dt = datetime.datetime.fromisoformat(s)
                return dt.date().isoformat()
            except Exception:
                return s.split("T")[0].split(" ")[0]

        def do_save():
            combined_new = entries['name_full'].get().strip()
            name_new, nick_new = self._split_name_and_nickname(combined_new)
            father_new = entries['father'].get().strip()
            mother_new = entries['mother'].get().strip()
            birth_info_new = entries['birth_info'].get().strip()
            enroll_new = sanitize_date_only(entries['enroll_date'].get().strip())
            camp_new = entries['camp'].get().strip()
            battalion_new = entries['battalion'].get().strip()
            chronic_new = self._normalize_for_save(txt_ch.get("1.0", tk.END))
            allergies_new = self._normalize_for_save(txt_al.get("1.0", tk.END))
            prev_inj_new = self._normalize_for_save(txt_pr.get("1.0", tk.END))
            notes_new = self._normalize_for_save(txt_no.get("1.0", tk.END))
            needs_new = int(edit_needs_var.get() or 0)
            c2 = self.conn.cursor()
            c2.execute("""
                UPDATE patients SET name=?, nickname=?, father=?, mother=?, birth_info=?, enroll_date=?, camp=?, battalion=?, chronic=?, allergies=?, previous_injuries=?, notes=?, needs_transfer=?
                WHERE id=?
            """, (name_new, nick_new, father_new, mother_new, birth_info_new, enroll_new, camp_new, battalion_new, chronic_new, allergies_new, prev_inj_new, notes_new, needs_new, pid))
            self.conn.commit()
            messagebox.showinfo("نجاح", "تم حفظ التعديلات.")
            dlg.grab_release(); dlg.destroy()
            self.load_filter_values()
            self.load_patients()
            if getattr(self, 'current_patient_id', None) == pid:
                self.load_patient(pid)

        self.make_button(btns, "حفظ", do_save, style="primary", width=12).pack(side=tk.LEFT, padx=6)
        self.make_button(btns, "إلغاء", lambda: (dlg.grab_release(), dlg.destroy()), style="secondary", width=12).pack(side=tk.LEFT, padx=6)

    def delete_selected_patient(self):
        sel = self.tree_patients.selection()
        if not sel:
            messagebox.showwarning("تنبيه", "اختر عنصرًا أولاً.")
            return
        pid = int(sel[0])
        if messagebox.askyesno("تأكيد", "هل تريد حذف هذا العنصر وكل مراجعته؟"):
            c = self.conn.cursor()
            c.execute("DELETE FROM visits WHERE patient_id=?", (pid,))
            c.execute("DELETE FROM patients WHERE id=?", (pid,))
            self.conn.commit()
            self.load_filter_values()
            self.load_patients()
            if getattr(self, 'current_patient_id', None) == pid:
                self.current_patient_id = None
                self.lbl_header.config(text="اختر عنصرًا من اليسار")
                for v in self.personal_vars.values(): v.set("")
                # مسح عرض الترحيل إن وُجد
                try:
                    self.var_needs_transfer.set(0)
                    self._update_needs_label()
                except Exception:
                    pass
                self.txt_chronic.delete("1.0", tk.END)
                self.txt_allergy.delete("1.0", tk.END)
                self.txt_prev_inj.delete("1.0", tk.END)
                self.txt_notes.delete("1.0", tk.END)
                for it in self.tree_visits.get_children(): self.tree_visits.delete(it)
                self.redraw_grid()

    # ----------------- مراجعات -----------------
    def load_visits_for_patient(self, pid):
        for it in self.tree_visits.get_children():
            self.tree_visits.delete(it)
        c = self.conn.cursor()
        # تم تعديل الاستعلام ليجلب عمود notes بدلاً من duration، ولتجاهل meds في الواجهة
        c.execute("""SELECT id, visit_date, visit_time, complaint, treatment, notes, rest, doctor
                     FROM visits WHERE patient_id=? ORDER BY visit_date DESC, visit_time DESC""", (pid,))
        rows = c.fetchall()
        palette = self.ROW_COLORS
        for i, r in enumerate(rows):
            vid, vdate, vtime, complaint, treatment, notes, rest, doctor = r
            vals = (self._display_default(vdate), self._display_default(vtime), self._display_default(complaint),
                    self._display_default(treatment), self._display_default(notes),
                    self._display_default(rest), self._display_default(doctor))
            tag = f"r{i % len(palette)}"
            self.tree_visits.insert("", tk.END, iid=str(vid), values=vals, tags=(tag,))
        for i in range(len(palette)):
            self.tree_visits.tag_configure(f"r{i}", background=palette[i], foreground="#e6eef6")
        self._autosize_treeview_columns(self.tree_visits)
        n = min(max(4, len(rows)), 12)
        self.tree_visits.config(height=n)
        self.root.update_idletasks()
        self.redraw_grid()

    def add_visit_dialog(self):
        pid = getattr(self, 'current_patient_id', None)
        if not pid:
            messagebox.showwarning("تنبيه", "اختر عنصرًا أولاً لإضافة مراجعة.")
            return
        dlg = self._open_dialog_sized("إضافة مراجعة جديدة", w_ratio=0.72, h_ratio=0.72)
        frm = ttk.Frame(dlg, padding=12); frm.pack(fill=tk.BOTH, expand=True)
        now = datetime.datetime.now()
        auto_date = now.date().isoformat()
        auto_time = now.strftime("%H:%M")
        # حذفت "الأدوية المقترحة" واستبدلت "مدة العلاج" بـ "ملاحظات"
        fields = [("تاريخ المراجعة (تلقائي):", "visit_date"), ("توقيت المراجعة (تلقائي):", "visit_time"),
                  ("الشكوى الطبية:", "complaint"), ("العلاج:", "treatment"),
                  ("ملاحظات:", "notes"), ("مدة الاستراحة:", "rest"), ("الطبيب المناوب:", "doctor")]
        entries = {}
        r = 0
        for label, key in fields:
            ttk.Label(frm, text=label).grid(row=r, column=0, sticky='w', pady=6)
            if key in ("complaint", "treatment", "notes"):
                txt = tk.Text(frm, height=4); self.style_text(txt); txt.grid(row=r, column=1, sticky='we', pady=6)
                entries[key] = txt
                self._bind_text_default_behavior(txt)
                txt.insert("1.0", "لا يوجد")
            elif key == "visit_date":
                sv = tk.StringVar(value=auto_date)
                ent = ttk.Entry(frm, textvariable=sv, justify='right', state='disabled')
                ent.grid(row=r, column=1, sticky='we', padx=6, pady=6)
                entries[key] = sv
            elif key == "visit_time":
                svt = tk.StringVar(value=auto_time)
                entt = ttk.Entry(frm, textvariable=svt, justify='right', state='disabled')
                entt.grid(row=r, column=1, sticky='we', padx=6, pady=6)
                entries[key] = svt
            else:
                sv = tk.StringVar()
                ttk.Entry(frm, textvariable=sv, justify='right').grid(row=r, column=1, sticky='we', padx=6, pady=6)
                entries[key] = sv
            frm.columnconfigure(1, weight=1)
            r += 1
        btns = ttk.Frame(frm); btns.grid(row=r, column=1, sticky='e', pady=8)

        def do_add():
            visit_date = entries['visit_date'].get().strip()
            visit_time = entries['visit_time'].get().strip()
            complaint = self._normalize_for_save(entries['complaint'].get("1.0", tk.END))
            treatment = self._normalize_for_save(entries['treatment'].get("1.0", tk.END))
            notes = self._normalize_for_save(entries['notes'].get("1.0", tk.END))
            rest = self._normalize_for_save(entries['rest'].get().strip()) if isinstance(entries['rest'], tk.StringVar) else ""
            doctor = self._normalize_for_save(entries['doctor'].get().strip()) if isinstance(entries['doctor'], tk.StringVar) else ""
            # شرط أساسي: لا يسمح بالحفظ إذا كانت خانة الطبيب فارغة
            if not doctor:
                messagebox.showwarning("تنبيه", "حقل اسم الطبيب مطلوب ولا يمكن تركه فارغًا.")
                return
            created_at = datetime.datetime.utcnow().isoformat()
            c = self.conn.cursor()
            c.execute("""
                INSERT INTO visits (patient_id, visit_date, visit_time, complaint, treatment, notes, rest, doctor, created_at)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
            """, (pid, visit_date, visit_time, complaint, treatment, notes, rest, doctor, created_at))
            self.conn.commit()
            messagebox.showinfo("نجاح", "تم إضافة المراجعة.")
            dlg.grab_release(); dlg.destroy()
            self.load_visits_for_patient(pid)

        self.make_button(btns, "إضافة", do_add, style="success", width=12).pack(side=tk.LEFT, padx=6)
        self.make_button(btns, "إلغاء", lambda: (dlg.grab_release(), dlg.destroy()), style="secondary", width=12).pack(side=tk.LEFT, padx=6)

    def edit_visit_dialog(self):
        sel = self.tree_visits.selection()
        if not sel:
            messagebox.showwarning("تنبيه", "اختر مراجعة للتعديل.")
            return
        vid = int(sel[0])
        c = self.conn.cursor()
        # جلب حقل notes بدلاً من duration، وتجاهل meds في الواجهة
        c.execute("SELECT visit_date, visit_time, complaint, treatment, notes, rest, doctor FROM visits WHERE id=?", (vid,))
        row = c.fetchone()
        if not row:
            messagebox.showerror("خطأ", "المراجعة غير موجودة.")
            return
        visit_date, visit_time, complaint, treatment, notes, rest, doctor = row
        dlg = self._open_dialog_sized("تحرير المراجعة", w_ratio=0.72, h_ratio=0.72)
        frm = ttk.Frame(dlg, padding=12); frm.pack(fill=tk.BOTH, expand=True)
        # ضبط التاريخ والوقت تلقائياً إلى الوقت المحلي عند فتح نافذة التحرير إذا كانت الحقول فارغة
        now = datetime.datetime.now()
        default_date = visit_date or now.date().isoformat()
        default_time = visit_time or now.strftime("%H:%M")

        ttk.Label(frm, text="تاريخ المراجعة (YYYY-MM-DD):").grid(row=0, column=0, sticky='w')
        sv_date = tk.StringVar(value=default_date); ttk.Entry(frm, textvariable=sv_date, justify='right').grid(row=0, column=1, sticky='we', padx=6, pady=6)
        ttk.Label(frm, text="توقيت المراجعة (HH:MM):").grid(row=1, column=0, sticky='w')
        sv_time = tk.StringVar(value=default_time); ttk.Entry(frm, textvariable=sv_time, justify='right').grid(row=1, column=1, sticky='we', padx=6, pady=6)
        ttk.Label(frm, text="الشكوى الطبية:").grid(row=2, column=0, sticky='nw')
        txt_cmp = tk.Text(frm, height=4); self.style_text(txt_cmp); txt_cmp.grid(row=2, column=1, sticky='we', pady=6); txt_cmp.insert(tk.END, complaint or "")
        self._bind_text_default_behavior(txt_cmp)
        if not (complaint and complaint.strip()): txt_cmp.delete("1.0", tk.END); txt_cmp.insert("1.0", "لا يوجد")
        ttk.Label(frm, text="العلاج:").grid(row=3, column=0, sticky='nw')
        txt_tr = tk.Text(frm, height=4); self.style_text(txt_tr); txt_tr.grid(row=3, column=1, sticky='we', pady=6); txt_tr.insert(tk.END, treatment or "")
        self._bind_text_default_behavior(txt_tr)
        if not (treatment and treatment.strip()): txt_tr.delete("1.0", tk.END); txt_tr.insert("1.0", "لا يوجد")
        # ملاحظة: تم استبدال Duration بحقل ملاحظات
        ttk.Label(frm, text="ملاحظات:").grid(row=4, column=0, sticky='nw')
        txt_notes = tk.Text(frm, height=3); self.style_text(txt_notes); txt_notes.grid(row=4, column=1, sticky='we', pady=6); txt_notes.insert(tk.END, notes or "")
        self._bind_text_default_behavior(txt_notes)
        if not (notes and notes.strip()): txt_notes.delete("1.0", tk.END); txt_notes.insert("1.0", "لا يوجد")
        ttk.Label(frm, text="مدة الاستراحة:").grid(row=5, column=0, sticky='w')
        sv_rs = tk.StringVar(value=rest or ""); ttk.Entry(frm, textvariable=sv_rs, justify='right').grid(row=5, column=1, sticky='we', padx=6, pady=6)
        ttk.Label(frm, text="الطبيب المناوب:").grid(row=6, column=0, sticky='w')
        sv_doc = tk.StringVar(value=doctor or ""); ttk.Entry(frm, textvariable=sv_doc, justify='right').grid(row=6, column=1, sticky='we', padx=6, pady=6)
        btns = ttk.Frame(frm); btns.grid(row=7, column=1, sticky='e', pady=8)

        def do_save():
            nd = sv_date.get().strip()
            nt = sv_time.get().strip()
            nc = self._normalize_for_save(txt_cmp.get("1.0", tk.END))
            ntreat = self._normalize_for_save(txt_tr.get("1.0", tk.END))
            nnotes = self._normalize_for_save(txt_notes.get("1.0", tk.END))
            nrs = self._normalize_for_save(sv_rs.get().strip())
            ndoc = self._normalize_for_save(sv_doc.get().strip())
            # شرط أساسي: اسم الطبيب مطلوب
            if not ndoc:
                messagebox.showwarning("تنبيه", "حقل اسم الطبيب مطلوب ولا يمكن تركه فارغًا.")
                return
            c2 = self.conn.cursor()
            c2.execute("""
                UPDATE visits SET visit_date=?, visit_time=?, complaint=?, treatment=?, notes=?, rest=?, doctor=?
                WHERE id=?
            """, (nd, nt, nc, ntreat, nnotes, nrs, ndoc, vid))
            self.conn.commit()
            messagebox.showinfo("نجاح", "تم حفظ التعديلات.")
            dlg.grab_release(); dlg.destroy()
            self.load_visits_for_patient(self.current_patient_id)

        self.make_button(btns, "حفظ", do_save, style="primary", width=12).pack(side=tk.LEFT, padx=6)
        self.make_button(btns, "إلغاء", lambda: (dlg.grab_release(), dlg.destroy()), style="secondary", width=12).pack(side=tk.LEFT, padx=6)

    def delete_visit(self):
        sel = self.tree_visits.selection()
        if not sel:
            messagebox.showwarning("تنبيه", "اختر مراجعة للحذف.")
            return
        try:
            vid = int(sel[0])
        except Exception:
            messagebox.showerror("خطأ", "معرف المراجعة غير صالح.")
            return
        if messagebox.askyesno("تأكيد", "هل تريد حذف هذه المراجعة؟"):
            c = self.conn.cursor()
            c.execute("DELETE FROM visits WHERE id=?", (vid,))
            self.conn.commit()
            pid = getattr(self, 'current_patient_id', None)
            if pid:
                self.load_visits_for_patient(pid)
            else:
                for it in self.tree_visits.get_children(): self.tree_visits.delete(it)
                try:
                    self.redraw_grid()
                except Exception:
                    pass

    # ----------------- عرض المراجعات وطباعة -----------------
    def show_all_visits_window(self):
        pid = getattr(self, 'current_patient_id', None)
        if not pid:
            messagebox.showwarning("تنبيه", "اختر عنصرًا أولاً.")
            return
        c = self.conn.cursor()
        c.execute("SELECT visit_date, visit_time, complaint, treatment, notes, rest, doctor FROM visits WHERE patient_id=? ORDER BY visit_date DESC, visit_time DESC", (pid,))
        rows = c.fetchall()
        wnd = self._open_dialog_sized("قائمة المراجعات الكاملة", w_ratio=0.8, h_ratio=0.78)
        inner = ttk.Frame(wnd, padding=8); inner.pack(fill=tk.BOTH, expand=True)
        txt = tk.Text(inner)
        txt.pack(fill=tk.BOTH, expand=True)
        for r in rows:
            # تأكد من عدد الأعمدة وتعامل آمن مع طول الصفوف المختلف
            if len(r) >= 7:
                visit_date, visit_time, complaint, treatment, notes, rest, doctor = r[:7]
            else:
                padded = list(r) + [""] * (7 - len(r))
                visit_date, visit_time, complaint, treatment, notes, rest, doctor = padded[:7]

            visit_date = self._display_default(visit_date)
            visit_time = self._display_default(visit_time)
            complaint = self._display_default(complaint)
            treatment = self._display_default(treatment)
            notes = self._display_default(notes)
            rest = self._display_default(rest)
            doctor = self._display_default(doctor)
            txt.insert(tk.END, f"--- تاريخ: {visit_date} | التوقيت: {visit_time} ---\n")
            txt.insert(tk.END, f"الطبيب المناوب: {doctor}\n")
            txt.insert(tk.END, f"الشكوى الطبية:\n{complaint}\n")
            txt.insert(tk.END, f"العلاج:\n{treatment}\n")
            txt.insert(tk.END, f"ملاحظات: {notes}\n")
            txt.insert(tk.END, f"مدة الاستراحة: {rest}\n\n")
        txt.configure(state=tk.NORMAL)
        btns = ttk.Frame(inner); btns.pack(fill=tk.X, pady=6)
        self.make_button(btns, "طباعة", lambda: self._print_text_widget_as_html(txt, title="قائمة المراجعات الكاملة"), style="primary", width=12).pack(side=tk.RIGHT, padx=6)
        self.make_button(btns, "إغلاق", lambda: (wnd.grab_release(), wnd.destroy()), style="secondary", width=6).pack(side=tk.RIGHT, padx=6)

    # ----------------- طباعة صفحة العنصر -----------------
    def print_patient_page(self):
        pid = getattr(self, 'current_patient_id', None)
        if not pid:
            messagebox.showwarning("تنبيه", "اختر عنصرًا أولاً للطباعة.")
            return
        c = self.conn.cursor()
        # جلب enroll_date أيضا
        c.execute("SELECT id,name,nickname,father,mother,birth_info,birthplace,dob,enroll_date,camp,battalion,chronic,allergies,previous_injuries,notes,needs_transfer,created_at FROM patients WHERE id=?", (pid,))
        p = c.fetchone()
        if not p:
            messagebox.showerror("خطأ", "المريض غير موجود.")
            return
        (pid, name, nickname, father, mother, birth_info, birthplace, dob, enroll_date, camp, battalion, chronic, allergies, prev_inj, notes, needs_transfer, created_at) = p
        c.execute("SELECT visit_date, visit_time, complaint, treatment, notes, rest, doctor FROM visits WHERE patient_id=? ORDER BY visit_date DESC, visit_time DESC", (pid,))
        visits = c.fetchall()
        full_name = f"{name} | {nickname}" if nickname else name
        if not birth_info:
            birth_info_val = ""
            if birthplace:
                birth_info_val = birthplace
            if dob:
                birth_info_val = f"{birth_info_val} | {dob}" if birth_info_val else dob
        else:
            birth_info_val = birth_info
        # ضبط عرض تاريخ الالتحاق ليظهر التاريخ فقط
        enroll_display = ""
        if enroll_date:
            try:
                enroll_display = datetime.datetime.fromisoformat(enroll_date).date().isoformat()
            except Exception:
                enroll_display = str(enroll_date).split("T")[0].split(" ")[0]
        needs_text = "نعم" if int(needs_transfer or 0) else "لا"
        patient_section = f"""
<div class="card">
<h3>معلومات العنصر</h3>
<p><strong>الاسم والكنية:</strong> {html.escape(full_name or 'لا يوجد')}</p>
<p><strong>اسم الأب:</strong> {html.escape(father or 'لا يوجد')}</p>
<p><strong>اسم الأم:</strong> {html.escape(mother or 'لا يوجد')}</p>
<p><strong>مكان وتاريخ الولادة:</strong> {html.escape(birth_info_val or 'لا يوجد')}</p>
<p><strong>تاريخ الالتحاق:</strong> {html.escape(enroll_display or 'لا يوجد')}</p>
<p><strong>المعسكر:</strong> {html.escape(camp or 'لا يوجد')} &nbsp; <strong>الكتيبة:</strong> {html.escape(battalion or 'لا يوجد')}</p>
<p><strong>يستوجب الترحيل طبياً:</strong> {html.escape(needs_text)}</p>
</div>
"""
        medical_section = f"""
<div class="card">
<h3>السجل الطبي</h3>
<p><strong>الأمراض المزمنة:</strong><br><pre>{html.escape(chronic or 'لا يوجد')}</pre></p>
<p><strong>الحساسية الدوائية:</strong><br><pre>{html.escape(allergies or 'لا يوجد')}</pre></p>
<p><strong>سوابق جراحية ومرضية وإصابات:</strong><br><pre>{html.escape(prev_inj or 'لا يوجد')}</pre></p>
<p><strong>ملاحظات عامة:</strong><br><pre>{html.escape(notes or 'لا يوجد')}</pre></p>
</div>
"""
        visits_html = "<div class='card'><h33>المراجعات</h3>"
        if not visits:
            visits_html += "<p>لا توجد مراجعات.</p>"
        else:
            for v in visits:
                visit_date, visit_time, complaint, treatment, notes, rest, doctor = v
                visit_date = visit_date or "لا يوجد"
                visit_time = visit_time or "لا يوجد"
                complaint = complaint or "لا يوجد"
                treatment = treatment or "لا يوجد"
                notes = notes or "لا يوجد"
                rest = rest or "لا يوجد"
                doctor = doctor or "لا يوجد"
                visits_html += f"""
<div style="border-top:1px solid #123; padding-top:8px; margin-top:8px;">
<p><strong>التاريخ:</strong> {html.escape(visit_date)} &nbsp; <strong>التوقيت:</strong> {html.escape(visit_time)}</p>
<p><strong>الطبيب المناوب:</strong> {html.escape(doctor)}</p>
<p><strong>الشكوى الطبية:</strong><br><pre>{html.escape(complaint)}</pre></p>
<p><strong>العلاج:</strong><br><pre>{html.escape(treatment)}</pre></p>
<p><strong>ملاحظات:</strong><br><pre>{html.escape(notes)}</pre></p>
<p><strong>مدة الاستراحة:</strong> {html.escape(rest)}</p>
</div>
"""
        visits_html += "</div>"
        body = patient_section + medical_section + visits_html
        self._export_html_and_open(body, title=f"صفحة العنصر - {full_name or 'لا يوجد'}")

    # ----------------- محصلة مراجعات الطبية (شاملة، قابلة للطباعة) -----------------
    def show_summary_dialog(self):
        dlg = self._open_dialog_sized("محصلة مراجعات الطبية (تقرير شامل)", w_ratio=0.7, h_ratio=0.7)
        frm = ttk.Frame(dlg, padding=12); frm.pack(fill=tk.BOTH, expand=True)

        topf = ttk.Frame(frm); topf.pack(fill=tk.X, pady=4)
        ttk.Label(topf, text="المعسكر:").pack(side=tk.RIGHT, padx=(0, 6))
        # تأكدنا هنا من تحويل values إلى قائمة (tkinter قد يعيد tuple)
        cb_camp_values = list(self.cb_camp['values']) if self.cb_camp['values'] is not None else []
        camp_values = [""] + (cb_camp_values[1:] if len(cb_camp_values) > 1 else [])
        camp_var = tk.StringVar(value="")
        camp_cb = ttk.Combobox(topf, values=camp_values, textvariable=camp_var, state="readonly", width=20, justify='right')
        camp_cb.pack(side=tk.RIGHT)

        ttk.Label(topf, text="الكتيبة:").pack(side=tk.RIGHT, padx=(8, 6))
        cb_batt_values = list(self.cb_battalion['values']) if self.cb_battalion['values'] is not None else []
        batt_values = [""] + (cb_batt_values[1:] if len(cb_batt_values) > 1 else [])
        batt_var = tk.StringVar(value="")
        batt_cb = ttk.Combobox(topf, values=batt_values, textvariable=batt_var, state="readonly", width=20, justify='right')
        batt_cb.pack(side=tk.RIGHT)

        ttk.Label(frm, text="نوع المحصلة:").pack(anchor='w', pady=(8, 0))
        mode_var = tk.StringVar(value="يومية")
        rb_frame = ttk.Frame(frm); rb_frame.pack(anchor='w', pady=6)
        ttk.Radiobutton(rb_frame, text="يومية", value="يومية", variable=mode_var).pack(side=tk.LEFT, padx=6)
        ttk.Radiobutton(rb_frame, text="أسبوعية", value="أسبوعية", variable=mode_var).pack(side=tk.LEFT, padx=6)
        ttk.Radiobutton(rb_frame, text="شهرية", value="شهرية", variable=mode_var).pack(side=tk.LEFT, padx=6)

        ttk.Label(frm, text="نطاق التاريخ (اختياري):").pack(anchor='w', pady=(8, 0))
        range_frame = ttk.Frame(frm); range_frame.pack(fill=tk.X, pady=4)
        start_var = tk.StringVar()
        end_var = tk.StringVar()
        ttk.Entry(range_frame, textvariable=start_var, width=15, justify='right').pack(side=tk.LEFT, padx=4)
        ttk.Label(range_frame, text=" إلى ").pack(side=tk.LEFT)
        ttk.Entry(range_frame, textvariable=end_var, width=15, justify='right').pack(side=tk.LEFT, padx=4)

        result_txt = tk.Text(frm, height=14); self.style_text(result_txt); result_txt.pack(fill=tk.BOTH, expand=True, pady=8)

        def normalize_key(d):
            if not d:
                return "غير محدد"
            return str(d)

        def sort_keys_for_mode(keys, mode):
            parsed = []
            others = []
            if mode == "يومية":
                pattern = re.compile(r"^\d{4}-\d{2}-\d{2}$")
                for k in keys:
                    if pattern.match(k):
                        parsed.append(k)
                    else:
                        others.append(k)
                parsed.sort(reverse=True)
                return parsed + sorted(others)
            elif mode == "أسبوعية":
                pattern = re.compile(r"^(\d{4})-W(\d{2})$")
                for k in keys:
                    m = pattern.match(k)
                    if m:
                        year = int(m.group(1)); week = int(m.group(2))
                        parsed.append((year, week, k))
                    else:
                        others.append(k)
                parsed.sort(key=lambda x: (x[0], x[1]), reverse=True)
                return [p[2] for p in parsed] + sorted(others)
            else:
                pattern = re.compile(r"^(\d{4})-(\d{2})$")
                for k in keys:
                    m = pattern.match(k)
                    if m:
                        year = int(m.group(1)); month = int(m.group(2))
                        parsed.append((year, month, k))
                    else:
                        others.append(k)
                parsed.sort(key=lambda x: (x[0], x[1]), reverse=True)
                return [p[2] for p in parsed] + sorted(others)

        def build_summary_html(title, header_info, ordered_counts):
            rows_html = ""
            for k, v in ordered_counts:
                rows_html += f"<tr><td style='text-align:right;padding:6px;border-bottom:1px solid #244'>{html.escape(str(k))}</td><td style='text-align:center;padding:6px;border-bottom:1px solid #244'>{html.escape(str(v))}</td></tr>"
            if not rows_html:
                rows_html = "<tr><td colspan='2' style='text-align:center;padding:8px'>لا توجد بيانات</td></tr>"
            header_html = "<br>".join([f"<strong>{html.escape(s)}</strong>" for s in header_info if s])
            html_body = f"""
<div class="card">
<h3>{html.escape(title)}</h3>
<p>{header_html}</p>
<table style="width:100%; border-collapse: collapse; margin-top:12px;">
<thead>
<tr><th style="text-align:right;padding:8px;border-bottom:2px solid #336">الفترة</th><th style="text-align:center;padding:8px;border-bottom:2px solid #336">عدد المراجعات</th></tr>
</thead>
<tbody>
{rows_html}
</tbody>
</table>
</div>
"""
            return html_body

        def do_generate():
            try:
                mode = mode_var.get()
                camp_filter = camp_var.get().strip()
                batt_filter = batt_var.get().strip()
                start = start_var.get().strip()
                end = end_var.get().strip()

                c = self.conn.cursor()
                sql = "SELECT v.visit_date FROM visits v JOIN patients p ON v.patient_id = p.id WHERE 1=1"
                params = []
                if camp_filter:
                    sql += " AND p.camp = ?"; params.append(camp_filter)
                if batt_filter:
                    sql += " AND p.battalion = ?"; params.append(batt_filter)
                if start:
                    sql += " AND v.visit_date >= ?"; params.append(start)
                if end:
                    sql += " AND v.visit_date <= ?"; params.append(end)
                c.execute(sql, params)
                rows = [r[0] for r in c.fetchall()]

                counts = {}
                for d in rows:
                    key_raw = normalize_key(d)
                    if mode == "يومية":
                        key = key_raw
                    else:
                        try:
                            dt = datetime.datetime.fromisoformat(str(d))
                            if mode == "أسبوعية":
                                y, w, _ = dt.isocalendar()
                                key = f"{y}-W{w:02d}"
                            else:
                                key = f"{dt.year}-{dt.month:02d}"
                        except Exception:
                            key = key_raw
                    counts[key] = counts.get(key, 0) + 1

                ordered_keys = sort_keys_for_mode(list(counts.keys()), mode)
                ordered_counts = [(k, counts[k]) for k in ordered_keys]

                # عرض في النافذة
                result_txt.configure(state=tk.NORMAL)
                result_txt.delete("1.0", tk.END)
                total = sum(counts.values())
                header = f"إجمالي المراجعات (الطبية): {total}\n"
                if camp_filter:
                    header += f"المعسكر: {camp_filter}  "
                if batt_filter:
                    header += f"الكتيبة: {batt_filter}  "
                if start or end:
                    header += f"  نطاق: {start or '-'} إلى {end or '-'}"
                header += "\n\n"
                result_txt.insert(tk.END, header)
                for k, v in ordered_counts:
                    result_txt.insert(tk.END, f"{k}: {v} مراجعة\n")
                result_txt.insert(tk.END, f"\nإجمالي المراجعات: {total}\n")
                result_txt.configure(state=tk.DISABLED)

                # بناء HTML مرتب للطباعة
                title = "محصلة مراجعات الطبية"
                header_info = [f"إجمالي المراجعات: {total}"]
                if camp_filter:
                    header_info.append(f"المعسكر: {camp_filter}")
                if batt_filter:
                    header_info.append(f"الكتيبة: {batt_filter}")
                if start or end:
                    header_info.append(f"نطاق: {start or '-'} إلى {end or '-'}")
                summary_html = build_summary_html(title, header_info, ordered_counts)
                full_html = f"{summary_html}"
                page_html = f"""<!doctype html>
<html lang="ar">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>{html.escape(title)}</title>
<style>
body {{ background: #0b1220; color: #e6eef6; font-family: Tahoma, Arial, sans-serif; direction: rtl; padding: 20px; }}
.container {{ max-width: 1100px; margin: auto; }}
.card {{ background: #071226; border: 1px solid #123; padding: 12px; margin-bottom: 10px; border-radius:6px; }}
table {{ width:100%; border-collapse: collapse; }}
th, td {{ padding:8px; border-bottom:1px solid #244; }}
th {{ background: #0e1720; color: #e6eef6; }}
@media print {{
  body {{ background: #fff; color: #000; }}
  .card {{ background: #fff; border: none; }}
}}
</style>
</head>
<body>
<div class="container">
{full_html}
</div>
</body>
</html>"""
                self.last_summary_html = page_html
            except Exception as ex:
                import traceback
                tb = traceback.format_exc()
                messagebox.showerror("خطأ في إنشاء المحصلة", f"حدث خطأ أثناء إنشاء المحصلة:\n{ex}\n\n{tb}")

        actions = ttk.Frame(frm); actions.pack(fill=tk.X, pady=6)
        self.make_button(actions, "إنشاء المحصلة", do_generate, style="primary", width=16).pack(side=tk.RIGHT, padx=6)

        def print_summary_html():
            if not getattr(self, 'last_summary_html', None):
                messagebox.showinfo("طباعة", "أنشئ المحصلة أولا ثم اضغط طباعة.")
                return
            try:
                fd, path = tempfile.mkstemp(suffix=".html", text=True)
                os.close(fd)
                with open(path, "w", encoding="utf-8") as f:
                    f.write(self.last_summary_html)
                webbrowser.open_new_tab('file://' + os.path.abspath(path))
            except Exception as e:
                messagebox.showerror("طباعة", f"فشل فتح صفحة الطباعة: {e}")

        self.make_button(actions, "طباعة التقرير (HTML)", print_summary_html, style="success", width=18).pack(side=tk.RIGHT, padx=6)

    # ----------------- استيراد/تصدير Excel -----------------
    def export_to_excel(self):
        if not PANDAS_AVAILABLE:
            messagebox.showwarning("مطلوب مكتبة", "خاصية التصدير إلى إكسل تحتاج pandas و openpyxl:\n\npip install pandas openpyxl")
            return
        path = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel files", "*.xlsx")])
        if not path:
            return
        c = self.conn.cursor()
        c.execute("SELECT id,name,nickname,birth_info,birthplace,dob,enroll_date,father,mother,camp,battalion,chronic,allergies,previous_injuries,notes,needs_transfer,created_at FROM patients")
        rows = c.fetchall()
        data = []
        for r in rows:
            pid, name, nick, birth_info, birthplace, dob, enroll_date, father, mother, camp, battalion, chronic, allergies, prev_inj, notes, needs_transfer, created_at = r
            name_full = f"{name} | {nick}" if nick else (name or "")
            if not birth_info:
                binfo = ""
                if birthplace:
                    binfo = birthplace
                if dob:
                    binfo = f"{binfo} | {dob}" if binfo else dob
            else:
                binfo = birth_info
            # ضمّن حالة الترحيل كـ 0/1
            needs_val = int(needs_transfer or 0)
            data.append((pid, name_full, father, mother, binfo, enroll_date, camp, battalion, chronic, allergies, prev_inj, notes, needs_val, created_at))
        cols = ["id", "name_full", "father", "mother", "birth_info", "enroll_date", "camp", "battalion", "chronic", "allergies", "previous_injuries", "notes", "needs_transfer", "created_at"]
        df = pd.DataFrame(data, columns=cols)
        try:
            df.to_excel(path, index=False)
            messagebox.showinfo("تم", f"تم تصدير البيانات إلى: {path}")
        except Exception as e:
            messagebox.showerror("خطأ", f"فشل التصدير: {e}")

    def import_from_excel(self):
        if not PANDAS_AVAILABLE:
            messagebox.showwarning("مطلوب مكتبة", "خاصية الاستيراد من إكسل تحتاج pandas و openpyxl:\n\npip install pandas openpyxl")
            return
        path = filedialog.askopenfilename(filetypes=[("Excel files", "*.xlsx;*.xls")])
        if not path:
            return
        try:
            df = pd.read_excel(path, dtype=str)
        except Exception as e:
            messagebox.showerror("خطأ", f"فشل قراءة الملف: {e}")
            return

        inserted = 0
        updated = 0
        skipped = 0
        c = self.conn.cursor()

        def cell_val(row, col):
            # امنع التعامل مع NaN و None وارجع سلسلة مفرّغة عند الفراغ
            if col not in row or pd.isna(row[col]):
                return ""
            v = row[col]
            return str(v).strip()

        def sanitize_date_only(s):
            s = (s or "").strip()
            if not s:
                return ""
            try:
                dt = datetime.datetime.fromisoformat(s)
                return dt.date().isoformat()
            except Exception:
                return s.split("T")[0].split(" ")[0]

        for _, row in df.iterrows():
            # استخراج الاسم والكنية باستخدام المنطق الموجود في التطبيق
            if 'name_full' in df.columns:
                combined = cell_val(row, 'name_full')
                name, nick = self._split_name_and_nickname(combined)
            else:
                name = cell_val(row, 'name')
                nick = cell_val(row, 'nickname')

            father = cell_val(row, 'father') if 'father' in df.columns else ""
            mother = cell_val(row, 'mother') if 'mother' in df.columns else ""
            birth_info = cell_val(row, 'birth_info') if 'birth_info' in df.columns else ""
            enroll_date = sanitize_date_only(cell_val(row, 'enroll_date')) if 'enroll_date' in df.columns else ""
            camp = cell_val(row, 'camp') if 'camp' in df.columns else ""
            battalion = cell_val(row, 'battalion') if 'battalion' in df.columns else ""
            chronic = cell_val(row, 'chronic') if 'chronic' in df.columns else ""
            allergies = cell_val(row, 'allergies') if 'allergies' in df.columns else ""
            prev_inj = cell_val(row, 'previous_injuries') if 'previous_injuries' in df.columns else ""
            notes = cell_val(row, 'notes') if 'notes' in df.columns else ""
            # قراءة حالة الترحيل إن وُجدت أعمدة متنوعة
            needs_transfer = 0
            for key in ('needs_transfer', 'needs_transfer_medical', 'is_transfer_needed'):
                if key in df.columns:
                    v = cell_val(row, key)
                    if v.lower() in ("1", "true", "yes", "نعم", "y", "t"):
                        needs_transfer = 1
                    else:
                        try:
                            needs_transfer = int(float(v)) if v != "" else 0
                        except Exception:
                            needs_transfer = 1 if v.strip().lower() in ('نعم', 'yes', 'true') else 0
                    break

            created_at = datetime.datetime.utcnow().isoformat()

            # معيار المطابقة الجديد: الاسم + الكنية + اسم الأب + اسم الأم (تجاهل id وكافة الأعمدة الأخرى)
            nm = self._normalize_for_save(name)
            nk = self._normalize_for_save(nick)
            fa = self._normalize_for_save(father)
            mo = self._normalize_for_save(mother)

            existing = None
            try:
                # استخدم COALESCE للتعامل مع NULLs في قاعدة البيانات
                c.execute("""
                    SELECT * FROM patients
                    WHERE COALESCE(name, '') = ?
                      AND COALESCE(nickname, '') = ?
                      AND COALESCE(father, '') = ?
                      AND COALESCE(mother, '') = ?
                    LIMIT 1
                """, (nm, nk, fa, mo))
                existing = c.fetchone()
            except Exception:
                existing = None

            if existing:
                # تحويل صف الموجود إلى dict لعمل مقارنة حقل بحقل
                cols = [d[0] for d in c.description]
                existing_dict = dict(zip(cols, existing))
                # الحقول التي نرغب بمقارنتها وتحديثها إن اختلفت (بما في ذلك الحقول الطبية/الإدارية)
                fields = ['name', 'nickname', 'father', 'mother', 'birth_info', 'enroll_date',
                          'camp', 'battalion', 'chronic', 'allergies', 'previous_injuries', 'notes', 'needs_transfer']
                new_values = [name, nick, father, mother, birth_info, enroll_date, camp, battalion,
                              chronic, allergies, prev_inj, notes, needs_transfer]
                need_update = False
                for fld, newv in zip(fields, new_values):
                    oldv = existing_dict.get(fld) or ""
                    # لضمان مقارنة رقمية لحقل needs_transfer
                    if fld == 'needs_transfer':
                        try:
                            oldn = int(existing_dict.get('needs_transfer') or 0)
                        except Exception:
                            oldn = 0
                        try:
                            newn = int(newv or 0)
                        except Exception:
                            newn = 1 if str(newv).strip().lower() in ('نعم', 'yes', 'true') else 0
                        if oldn != newn:
                            need_update = True
                            break
                    else:
                        if self._normalize_for_save(oldv) != self._normalize_for_save(newv):
                            need_update = True
                            break
                if need_update:
                    # نفذ تحديثًا شاملًا للحقول أعلاه (نترك created_at كما هو)
                    try:
                        c.execute("""
                            UPDATE patients
                            SET name=?, nickname=?, father=?, mother=?, birth_info=?, enroll_date=?,
                                camp=?, battalion=?, chronic=?, allergies=?, previous_injuries=?, notes=?, needs_transfer=?
                            WHERE id=?
                        """, (name, nick, father, mother, birth_info, enroll_date, camp, battalion,
                              chronic, allergies, prev_inj, notes, needs_transfer, existing_dict['id']))
                        updated += 1
                    except Exception:
                        # في حال فشل التحديث، اعتبر أنه تم تخطيه
                        skipped += 1
                else:
                    skipped += 1
            else:
                # أدخل سجل جديد
                try:
                    c.execute("""
                        INSERT INTO patients (name,nickname,father,mother,birth_info,enroll_date,camp,battalion,chronic,allergies,previous_injuries,notes,needs_transfer,created_at)
                        VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?)
                    """, (name, nick, father, mother, birth_info, enroll_date, camp, battalion,
                          chronic, allergies, prev_inj, notes, needs_transfer, created_at))
                    inserted += 1
                except Exception:
                    skipped += 1

        self.conn.commit()
        messagebox.showinfo("استيراد", f"تم إدراج {inserted} عنصر، تحديث {updated} عنصر، تخطي {skipped} عنصر (مطابق أو فشل).")
        self.load_filter_values()
        self.load_patients()

    # ----------------- بحث داخل السجل الطبي -----------------
    def search_medical_records(self):
        key = (self.var_med_search.get() or "").strip()
        only_transfer = int(getattr(self, 'var_search_needs_transfer', tk.IntVar()).get() or 0)
        if not key and not only_transfer:
            messagebox.showinfo("بحث بالسجل الطبي", "أدخل كلمة للبحث داخل السجل الطبي أو فعّل فلتر 'يستوجب الترحيل'.")
            return
        like = f"%{key}%"
        c = self.conn.cursor()
        sql = """
            SELECT id, name, nickname, camp, battalion
            FROM patients
            WHERE 1=1
        """
        params = []
        # إذا وُجدت كلمة بحث، نضيف شروط LIKE على حقول السجل الطبي
        if key:
            sql += """
               AND (
                   COALESCE(chronic,'') LIKE ?
                   OR COALESCE(allergies,'') LIKE ?
                   OR COALESCE(previous_injuries,'') LIKE ?
                   OR COALESCE(notes,'') LIKE ?
               )
            """
            params += [like, like, like, like]
        # إذا طلب المستخدم فقط من يستوجب الترحيل
        if only_transfer:
            sql += " AND COALESCE(needs_transfer,0)=1"
        sql += " ORDER BY id DESC"
        c.execute(sql, params)
        rows = c.fetchall()
        if not rows:
            if only_transfer and not key:
                messagebox.showinfo("نتائج البحث", f'لم يتم العثور على عناصر تستوجب الترحيل طبياً.')
            else:
                messagebox.showinfo("نتائج البحث", f'لم يتم العثور على نتائج تحتوي "{key}" في السجل الطبي.')
            return
        # عرض النتائج في الشجرة (مؤقتًا) وتحديد أول نتيجة
        for it in self.tree_patients.get_children():
            self.tree_patients.delete(it)
        for r in rows:
            pid, name, nick, camp, battalion = r
            name_full = f"{name} | {nick}" if nick else (name or "")
            self.tree_patients.insert("", tk.END, iid=str(pid), values=(name_full, camp or "", battalion or ""))
        # اختر العنصر الأول
        first_id = str(rows[0][0])
        try:
            self.tree_patients.selection_set(first_id)
            self.tree_patients.see(first_id)
            self.load_patient(int(first_id))
        except Exception:
            pass
        messagebox.showinfo("نتائج البحث", f"تم العثور على {len(rows)} نتيجة. تم عرض النتائج في قائمة الأسماء.")

    def clear_medical_search(self):
        self.var_med_search.set("")
        # إرجاع فلتر الترحيل إلى الحالة الافتراضية (غير مفعل)
        if hasattr(self, 'var_search_needs_transfer'):
            try:
                self.var_search_needs_transfer.set(0)
            except Exception:
                pass
        self.load_patients()
        messagebox.showinfo("مسح البحث", "تم استرجاع قائمة الأسماء الكاملة.")

    # ----------------- مساعدة الأعمدة والشبكة -----------------
    def _autosize_treeview_columns(self, tree):
        font = tkfont.Font()
        for col in tree['columns']:
            header = tree.heading(col)['text']
            max_w = font.measure(header + "  ")
            for iid in tree.get_children():
                txt = str(tree.set(iid, col) or "")
                w = font.measure(txt + "  ")
                if w > max_w:
                    max_w = w
            max_w += 16
            tree.column(col, width=max_w, minwidth=max_w, stretch=False)

    def _enforce_column_widths(self):
        try:
            self._autosize_treeview_columns(self.tree_visits)
            self.redraw_grid()
        except Exception:
            pass

    def redraw_grid(self):
        try:
            tree = self.tree_visits
            canvas = self.grid_canvas
            canvas.delete("grid")
            width = tree.winfo_width()
            height = tree.winfo_height()
            if width <= 0 or height <= 0:
                return
            canvas.config(width=width, height=height)
            x = 0
            for col in tree['columns']:
                col_w = tree.column(col, 'width')
                try:
                    col_w = int(col_w)
                except:
                    col_w = 120
                x += col_w
                canvas.create_line(x, 0, x, height, fill="#0f1720", tags="grid")
            for iid in tree.get_children():
                b = tree.bbox(iid)
                if b:
                    _, y, _, h = b
                    canvas.create_line(0, y + h, width, y + h, fill="#0f1720", tags="grid")
        except Exception:
            pass

    # ----------------- طباعة HTML مساعدة -----------------
    def _export_html_and_open(self, html_body, title="طباعة"):
        try:
            html_page = f"""<!doctype html>
<html lang="ar">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>{html.escape(title)}</title>
<style>
body {{ background: #0b1220; color: #e6eef6; font-family: Tahoma, Arial, sans-serif; direction: rtl; padding: 20px; }}
.container {{ max-width: 1100px; margin: auto; }}
.header {{ text-align: center; margin-bottom: 10px; }}
.card {{ background: #071226; border: 1px solid #123; padding: 12px; margin-bottom: 10px; border-radius:6px; }}
pre {{ white-space: pre-wrap; word-wrap: break-word; font-family: Tahoma, Arial, sans-serif; }}
table {{ width:100%; border-collapse: collapse; }}
th, td {{ padding:8px; border-bottom:1px solid #244; }}
th {{ background: #0e1720; color: #e6eef6; }}
@media print {{
  body {{ background: #fff; color: #000; }}
  .card {{ background: #fff; border: none; }}
}}
</style>
</head>
<body>
<div class="container">
<div class="header"><h2>{html.escape(title)}</h2></div>
{html_body}
</div>
</body>
</html>
"""
            fd, path = tempfile.mkstemp(suffix=".html", text=True)
            os.close(fd)
            with open(path, "w", encoding="utf-8") as f:
                f.write(html_page)
            webbrowser.open_new_tab('file://' + os.path.abspath(path))
            return True
        except Exception as e:
            messagebox.showerror("طباعة", f"فشل إنشاء صفحة الطباعة: {e}")
            return False

    def _print_text_widget_as_html(self, txt_widget, title="طباعة"):
        content = txt_widget.get("1.0", tk.END).strip()
        if not content:
            messagebox.showinfo("طباعة", "لا يوجد محتوى للطباعة.")
            return
        escaped = html.escape(content)
        body = f"<div class='card'><pre>{escaped}</pre></div>"
        self._export_html_and_open(body, title=title)

    # ----------------- نوافذ مساعدة -----------------
    def _open_dialog_sized(self, title, w_ratio=0.78, h_ratio=0.78, min_w=820, min_h=580):
        geom = self.root.geometry()
        parts = geom.split('+')
        wh = parts[0]
        x = int(parts[1]) if len(parts) > 1 else self.root.winfo_x()
        y = int(parts[2]) if len(parts) > 2 else self.root.winfo_y()
        w_main, h_main = map(int, wh.split('x'))
        w = max(min_w, int(w_main * w_ratio))
        h = max(min_h, int(h_main * h_ratio))
        offset_x = x + max(20, (w_main - w) // 2)
        offset_y = y + max(20, (h_main - h) // 2)
        dlg = tk.Toplevel(self.root)
        dlg.title(title)
        dlg.transient(self.root)
        dlg.geometry(f"{w}x{h}+{offset_x}+{offset_y}")
        dlg.minsize(min_w, min_h)
        dlg.grab_set()
        return dlg

    def close(self):
        try:
            self.conn.close()
        except:
            pass
        self.root.quit()

# ----------------- تشغيل -----------------
def main():
    create_db_and_migrate()
    if USE_BOOTSTRAP:
        app = tb.Window(themename="darkly")
        clinic = ClinicApp(app)
        app.protocol("WM_DELETE_WINDOW", clinic.close)
        app.mainloop()
    else:
        root = tk.Tk()
        clinic = ClinicApp(root)
        root.protocol("WM_DELETE_WINDOW", clinic.close)
        root.mainloop()

if __name__ == "__main__":
    main()