import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
from datetime import datetime
import os, warnings

warnings.filterwarnings('ignore')
plt.style.use('seaborn-v0_8-whitegrid')

# ─── Color Palette ───────────────
CLR = {
    "bg":        "#F0F4F8",
    "header":    "#1A56DB",
    "header2":   "#1E429F",
    "accent":    "#3F83F8",
    "success":   "#0E9F6E",
    "warning":   "#FF5A1F",
    "card":      "#FFFFFF",
    "text":      "#111928",
    "muted":     "#6B7280",
    "border":    "#E5E7EB",
    "hover":     "#EBF5FF",
}


# ─── App ──────────────────────────
class ExcelAnalyzer:
    def __init__(self, root):
        self.root = root
        self.root.title("Excel Data Cleaning & Analysis Tool ")
        self.root.geometry("1300x800")
        self.root.configure(bg=CLR["bg"])
        self.df = self.original_df = self.file_path = None
        self.history = []
        self._canvas_widget = None
        self._apply_styles()
        self._create_test_file()
        self._build_ui()

    # ── Style ───────────────────
    def _apply_styles(self):
        s = ttk.Style()
        s.theme_use("clam")
        s.configure("TNotebook",          background=CLR["bg"], borderwidth=0)
        s.configure("TNotebook.Tab",      background=CLR["border"], foreground=CLR["muted"],
                    font=("Segoe UI", 10, "bold"), padding=[14, 6])
        s.map("TNotebook.Tab",
              background=[("selected", CLR["card"])],
              foreground=[("selected", CLR["header"])])
        s.configure("TFrame",             background=CLR["bg"])
        s.configure("TLabel",             background=CLR["bg"], foreground=CLR["text"],
                    font=("Segoe UI", 10))
        s.configure("TButton",            background=CLR["accent"], foreground="white",
                    font=("Segoe UI", 9, "bold"), borderwidth=0, padding=[10, 5])
        s.map("TButton",
              background=[("active", CLR["header"])],
              foreground=[("active", "white")])
        s.configure("Accent.TButton",     background=CLR["success"], foreground="white",
                    font=("Segoe UI", 9, "bold"), borderwidth=0, padding=[10, 5])
        s.configure("Warn.TButton",       background=CLR["warning"], foreground="white",
                    font=("Segoe UI", 9, "bold"), borderwidth=0, padding=[10, 5])
        s.configure("TLabelframe",        background=CLR["card"], bordercolor=CLR["border"],
                    relief="flat")
        s.configure("TLabelframe.Label",  background=CLR["card"], foreground=CLR["header"],
                    font=("Segoe UI", 10, "bold"))
        s.configure("Treeview",           background=CLR["card"], foreground=CLR["text"],
                    rowheight=26, fieldbackground=CLR["card"], font=("Segoe UI", 9))
        s.configure("Treeview.Heading",   background=CLR["header"], foreground="white",
                    font=("Segoe UI", 9, "bold"))
        s.map("Treeview", background=[("selected", CLR["hover"])],
              foreground=[("selected", CLR["header"])])
        s.configure("TCombobox",          fieldbackground=CLR["card"])
        s.configure("TEntry",             fieldbackground=CLR["card"])
        s.configure("Horizontal.TProgressbar", background=CLR["accent"])

    # ── Test file ────────────────────────────
    def _create_test_file(self):
        if os.path.exists("test_data.csv"):
            return
        pd.DataFrame({
            'Name': ['Alice Johnson', 'Bob Smith', 'Carol Davis', 'David Brown', 'Emma Wilson',
                     'Frank Miller', 'Grace Lee', 'Henry Clark', 'Ivy Adams', 'Jack White',
                     'Karen Hill', 'Leo Turner', 'Mia Scott', 'Bob Smith', 'Alice Johnson'],
            'Age': [25, 34, None, 45, 29, 38, 31, 42, 27, 36, None, 52, 23, 34, 25],
            'Email': ['alice@x.com', 'bob@x.com', 'carol@x.com', None, 'emma@x.com',
                      'frank@x.com', 'grace@x.com', 'henry@x.com', 'ivy@x.com', 'jack@x.com',
                      'karen@x.com', 'leo@x.com', None, 'bob@x.com', 'alice@x.com'],
            'Department': ['IT', 'HR', 'Finance', 'Marketing', 'IT', 'HR', 'Finance', 'Marketing', 'IT', 'HR',
                           'Finance', 'Marketing', 'IT', 'HR', 'IT'],
            'Salary': [55000, 62000, 48000, 71000, 59000, 64000, 51000, 73000, 56000, 61000,
                       49000, 88000, 42000, 62000, 55000],
            'Join_Date': ['2023-01-15', '2022-06-20', '2024-03-10', '2021-11-05', '2023-09-12',
                          '2022-08-18', '2024-02-28', '2021-12-01', '2023-05-20', '2022-10-15',
                          '2023-07-08', '2020-03-22', '2024-06-01', '2022-06-20', '2023-01-15'],
            'Score': [85, 92, 78, 95, None, 88, 91, 94, 82, 89, 76, 97, 71, 92, 85],
            'Bonus': [5500, 6200, 4800, 7100, 5900, 6400, 5100, 7300, 5600, 6100,
                      None, 8800, None, 6200, 5500],
            'Gender': ['F', 'M', 'F', 'M', 'F', 'M', 'F', 'M', 'F', 'M', 'F', 'M', 'F', 'M', 'F'],
            'Experience': [3, 8, 5, 15, 4, 10, 6, 14, 3, 9, 4, 20, 1, 8, 3],
            'Location': ['New York', 'Los Angeles', 'Chicago', 'Houston', 'Phoenix',
                         'Philadelphia', 'San Antonio', 'San Diego', 'Dallas', 'Austin',
                         'Jacksonville', 'San Francisco', 'Columbus', None, 'New York'],
            'Status': ['Active', 'Active', 'Active', 'Active', 'Active', 'Active', 'Active',
                       'Active', 'Active', 'Active', 'Active', 'Active', 'Probation', 'Active', 'Active'],
        }).to_csv("test_data.csv", index=False)

    # ── UI ────────────────────────
    def _build_ui(self):
        # Header
        hdr = tk.Frame(self.root, bg=CLR["header"], height=64)
        hdr.pack(fill="x")
        (tk.Label(hdr, text="  Excel Data Cleaning & Analysis Tool ",
                 font=("Segoe UI", 18, "bold"), bg=CLR["header"], fg="white")
         .pack(side="left", padx=20, pady=12))
        self.file_lbl = tk.Label(hdr, text="", font=("Segoe UI", 10),
                                  bg=CLR["header"], fg="#BFDBFE")
        self.file_lbl.pack(side="left", padx=10)

        # Notebook
        nb = ttk.Notebook(self.root)
        nb.pack(fill="both", expand=True, padx=12, pady=8)
        self._tab_data(nb)
        self._tab_clean(nb)
        self._tab_analysis(nb)
        self._tab_filter(nb)
        self._tab_viz(nb)
        self._tab_history(nb)

        # Status bar
        self.status_var = tk.StringVar(value="  Ready — load a file or use test_data.csv")
        tk.Label(self.root, textvariable=self.status_var, bg=CLR["border"],
                 fg=CLR["muted"], font=("Segoe UI", 9), anchor="w",
                 padx=10).pack(side="bottom", fill="x")

    # ── Tab: Data View ────────────────
    def _tab_data(self, nb):
        tab = ttk.Frame(nb); nb.add(tab, text=" Data View")

        bar = tk.Frame(tab, bg=CLR["card"], pady=6); bar.pack(fill="x", padx=10, pady=(8,0))
        tk.Frame(bar, bg=CLR["card"]).pack(side="left", padx=5)
        for txt, cmd in [(" Load File", self.load_file),
                         (" Refresh",   self.refresh_view),
                         (" Save Data", self.save_data),
                         (" Undo",       self.undo)]:
            ttk.Button(bar, text=txt, command=cmd).pack(side="left", padx=4)

        self.info_lbl = ttk.Label(bar, text="No file loaded", foreground=CLR["muted"])
        self.info_lbl.pack(side="right", padx=12)

        sf = tk.Frame(tab, bg=CLR["bg"]); sf.pack(fill="x", padx=10, pady=4)
        ttk.Label(sf, text="🔍 Quick Search:").pack(side="left")
        self.qsearch = ttk.Entry(sf, width=30); self.qsearch.pack(side="left", padx=5)
        ttk.Button(sf, text="Find", command=self.quick_find).pack(side="left")

        tf = tk.Frame(tab, bg=CLR["bg"]); tf.pack(fill="both", expand=True, padx=10, pady=6)
        self.tree = ttk.Treeview(tf, show="headings")
        ys = ttk.Scrollbar(tf, orient="vertical",   command=self.tree.yview)
        xs = ttk.Scrollbar(tf, orient="horizontal",  command=self.tree.xview)
        self.tree.configure(yscrollcommand=ys.set, xscrollcommand=xs.set)
        ys.pack(side="right", fill="y"); xs.pack(side="bottom", fill="x")
        self.tree.pack(fill="both", expand=True)

    # ── Tab: Cleaning ───────────────
    def _tab_clean(self, nb):
        tab = ttk.Frame(nb); nb.add(tab, text="  Cleaning")

        # Missing values
        mf = ttk.LabelFrame(tab, text="Handle Missing Values", padding=10); mf.pack(fill="x", padx=12, pady=8)
        row1 = tk.Frame(mf, bg=CLR["card"]); row1.pack(fill="x", pady=4)
        ttk.Button(row1, text=" Drop Rows",    command=lambda: self._drop_missing("rows"),
                   style="Warn.TButton").pack(side="left", padx=5)
        ttk.Button(row1, text=" Drop Columns", command=lambda: self._drop_missing("cols"),
                   style="Warn.TButton").pack(side="left", padx=5)

        row2 = tk.Frame(mf, bg=CLR["card"]); row2.pack(fill="x", pady=4)
        ttk.Label(row2, text="Fill numeric with:", background=CLR["card"]).pack(side="left", padx=5)
        self.fill_method = ttk.Combobox(row2, values=["mean","median","mode","0","custom"], width=9)
        self.fill_method.set("mean"); self.fill_method.pack(side="left", padx=5)
        self.custom_val = ttk.Entry(row2, width=8); self.custom_val.insert(0,"0");
        self.custom_val.pack(side="left", padx=5)
        ttk.Button(row2, text="Fill Missing", command=self.fill_missing, style="Accent.TButton").pack(side="left", padx=5)

        # Duplicates
        df2 = ttk.LabelFrame(tab, text="Duplicates", padding=10); df2.pack(fill="x", padx=12, pady=8)
        r = tk.Frame(df2, bg=CLR["card"]); r.pack(fill="x")
        ttk.Button(r, text="🗑 Remove Duplicates", command=self.remove_duplicates,
                   style="Warn.TButton").pack(side="left", padx=5)
        ttk.Button(r, text=" Show Duplicates",   command=self.show_duplicates).pack(side="left", padx=5)

        # Column tools
        cf = ttk.LabelFrame(tab, text="Column Tools", padding=10); cf.pack(fill="x", padx=12, pady=8)
        r2 = tk.Frame(cf, bg=CLR["card"]); r2.pack(fill="x", pady=4)
        ttk.Button(r2, text=" Clean Column Names",  command=self.clean_col_names).pack(side="left", padx=5)
        ttk.Button(r2, text=" Trim Whitespace",     command=self.trim_whitespace).pack(side="left", padx=5)
        ttk.Button(r2, text=" Auto-Detect Issues",  command=self.auto_detect).pack(side="left", padx=5)

        # Type conversion
        tf = ttk.LabelFrame(tab, text="Data Type Conversion", padding=10); tf.pack(fill="x", padx=12, pady=8)
        r3 = tk.Frame(tf, bg=CLR["card"]); r3.pack(fill="x")
        ttk.Label(r3, text="Column:", background=CLR["card"]).pack(side="left", padx=5)
        self.conv_col = ttk.Combobox(r3, width=15); self.conv_col.pack(side="left", padx=5)
        ttk.Label(r3, text="→", background=CLR["card"]).pack(side="left")
        self.conv_type = ttk.Combobox(r3, values=["int","float","str","datetime","category"], width=10)
        self.conv_type.pack(side="left", padx=5)
        ttk.Button(r3, text="Convert", command=self.convert_dtype).pack(side="left", padx=5)

    # ── Tab: Analysis ───────────────────
    def _tab_analysis(self, nb):
        tab = ttk.Frame(nb); nb.add(tab, text="  Analysis")
        bar = tk.Frame(tab, bg=CLR["bg"]); bar.pack(fill="x", padx=12, pady=8)
        ttk.Button(bar, text=" Full Report",         command=self.full_report).pack(side="left", padx=4)
        ttk.Button(bar, text=" Numeric Stats",       command=self.numeric_stats).pack(side="left", padx=4)
        ttk.Button(bar, text=" Categorical Summary", command=self.cat_summary).pack(side="left", padx=4)
        (ttk.Button(bar, text=" Export Report",       command=self.export_report, style="Accent.TButton")
         .pack(side="left", padx=4))
        self.stats_text = scrolledtext.ScrolledText(tab, bg=CLR["card"], fg=CLR["text"],
                                                     font=("Consolas", 10), relief="flat", padx=10, pady=10)
        self.stats_text.pack(fill="both", expand=True, padx=12, pady=6)

    # ── Tab: Filter / Search ────────────
    def _tab_filter(self, nb):
        tab = ttk.Frame(nb); nb.add(tab, text=" Filter / Search")

        ff = ttk.LabelFrame(tab, text="Filter Data", padding=10); ff.pack(fill="x", padx=12, pady=8)
        for i, (attr_col, attr_op, attr_val) in enumerate([
                ("fcol1","fop1","fval1"), ("fcol2","fop2","fval2")]):
            r = tk.Frame(ff, bg=CLR["card"]); r.pack(fill="x", pady=4)
            if i == 1:
                ttk.Label(r, text="AND / OR:", background=CLR["card"]).pack(side="left", padx=5)
                self.logic = ttk.Combobox(r, values=["AND","OR"], width=5)
                self.logic.set("AND"); self.logic.pack(side="left", padx=5)
            else:
                tk.Label(r, text="  Condition 1:", bg=CLR["card"],
                         font=("Segoe UI",9,"bold"), fg=CLR["muted"]).pack(side="left", padx=5)
            ttk.Label(r, text="Column:", background=CLR["card"]).pack(side="left", padx=5)
            cb = ttk.Combobox(r, width=14); cb.pack(side="left", padx=3)
            setattr(self, attr_col, cb)
            ttk.Label(r, text="Op:", background=CLR["card"]).pack(side="left", padx=3)
            op = ttk.Combobox(r, values=["==",">","<",">=","<=","contains","not contains"], width=12)
            op.set("=="); op.pack(side="left", padx=3)
            setattr(self, attr_op, op)
            ttk.Label(r, text="Value:", background=CLR["card"]).pack(side="left", padx=3)
            ent = ttk.Entry(r, width=18); ent.pack(side="left", padx=3)
            setattr(self, attr_val, ent)

        br = tk.Frame(ff, bg=CLR["card"]); br.pack(pady=8)
        (ttk.Button(br, text=" Apply Filter",  command=self.apply_filter, style="Accent.TButton")
         .pack(side="left", padx=5))
        ttk.Button(br, text=" Reset Filter",  command=self.reset_filter).pack(side="left", padx=5)

        sf = ttk.LabelFrame(tab, text="Search Data", padding=10); sf.pack(fill="x", padx=12, pady=8)
        sr = tk.Frame(sf, bg=CLR["card"]); sr.pack(fill="x")
        ttk.Label(sr, text="Term:", background=CLR["card"]).pack(side="left", padx=5)
        self.search_term = ttk.Entry(sr, width=28); self.search_term.pack(side="left", padx=5)
        ttk.Label(sr, text="In:", background=CLR["card"]).pack(side="left", padx=5)
        self.search_col = ttk.Combobox(sr, width=14); self.search_col.pack(side="left", padx=5)
        self.case_sens = tk.BooleanVar()
        ttk.Checkbutton(sr, text="Case-sensitive", variable=self.case_sens).pack(side="left", padx=8)
        ttk.Button(sr, text=" Search", command=self.search_data).pack(side="left", padx=5)

        rf = ttk.LabelFrame(tab, text="Results", padding=6); rf.pack(fill="both",
                                                                     expand=True, padx=12, pady=6)
        self.res_tree = ttk.Treeview(rf, show="headings")
        ry = ttk.Scrollbar(rf, orient="vertical",   command=self.res_tree.yview)
        rx = ttk.Scrollbar(rf, orient="horizontal",  command=self.res_tree.xview)
        self.res_tree.configure(yscrollcommand=ry.set, xscrollcommand=rx.set)
        ry.pack(side="right", fill="y"); rx.pack(side="bottom", fill="x")
        self.res_tree.pack(fill="both", expand=True)
        self.res_lbl = ttk.Label(rf, text=""); self.res_lbl.pack()

    # ── Tab: Visualizations ────────────────
    def _tab_viz(self, nb):
        tab = ttk.Frame(nb); nb.add(tab, text="  Visualizations")
        bar = tk.Frame(tab, bg=CLR["bg"]); bar.pack(fill="x", padx=12, pady=8)
        ttk.Label(bar, text="Chart:").pack(side="left")
        self.chart_type = ttk.Combobox(bar, values=["Histogram","Bar Chart",
                                                    "Box Plot","Line Chart","Scatter Plot"], width=14)
        self.chart_type.set("Histogram"); self.chart_type.pack(side="left", padx=6)
        ttk.Label(bar, text="X:").pack(side="left", padx=(12,4))
        self.vcol_x = ttk.Combobox(bar, width=14); self.vcol_x.pack(side="left", padx=4)
        ttk.Label(bar, text="Y:").pack(side="left", padx=(12,4))
        self.vcol_y = ttk.Combobox(bar, width=14); self.vcol_y.pack(side="left", padx=4)
        (ttk.Button(bar, text=" Generate", command=self.generate_chart, style="Accent.TButton")
         .pack(side="left", padx=12))
        ttk.Button(bar, text=" Save Chart", command=self.save_chart).pack(side="left", padx=4)
        self.chart_frame = ttk.Frame(tab); self.chart_frame.pack(fill="both", expand=True, padx=12, pady=6)

    # ── Tab: History ─────────────
    def _tab_history(self, nb):
        tab = ttk.Frame(nb); nb.add(tab, text="  History")
        tk.Label(tab, text="Action History", font=("Segoe UI",12,"bold"),
                 bg=CLR["bg"], fg=CLR["header"]).pack(anchor="w", padx=15, pady=8)
        self.hist_text = scrolledtext.ScrolledText(tab, bg=CLR["card"], fg=CLR["text"],
                                                    font=("Consolas",10), relief="flat", padx=10)
        self.hist_text.pack(fill="both", expand=True, padx=12, pady=4)
        ttk.Button(tab, text="Clear History", command=lambda: self.hist_text.delete
        ("1.0","end")).pack(pady=8)

    # ════════
    # HELPERS
    # ═════════
    def _guard(self):
        if self.df is None:
            messagebox.showwarning("No Data", "Please load a file first."); return False
        return True

    def _set_status(self, msg):
        self.status_var.set(msg)
        self.root.update_idletasks()
        ts = datetime.now().strftime("%H:%M:%S")
        self.hist_text.insert("end", f"[{ts}] {msg}\n")
        self.hist_text.see("end")

    def _save_snapshot(self):
        if self.df is not None:
            self.history.append(self.df.copy())
            if len(self.history) > 30: self.history.pop(0)

    def _load_tree(self, tree, df, limit=200):
        tree.delete(*tree.get_children())
        cols = list(df.columns)
        tree["columns"] = cols
        for c in cols:
            tree.heading(c, text=c)
            tree.column(c, width=120, anchor="w")
        for _, row in df.head(limit).iterrows():
            tree.insert("", "end", values=[str(v) if pd.notna(v) else "NaN" for v in row])

    def _update_combos(self):
        if self.df is None: return
        cols = list(self.df.columns)
        all_cols = ["All Columns"] + cols
        for cb in [self.vcol_x, self.vcol_y, self.fcol1, self.fcol2,
                   self.search_col, self.conv_col]:
            cb["values"] = all_cols if cb is self.search_col else cols

    # ═════════════
    # FILE OPERATIONS
    # ═════════════
    def load_file(self):
        fp = filedialog.askopenfilename(
            filetypes=[("Excel/CSV", "*.xlsx *.xls *.csv"), ("All", "*.*")])
        if not fp: return
        try:
            self.df = pd.read_excel(fp) if fp.endswith((".xlsx",".xls"))\
                else pd.read_csv(fp, encoding="utf-8")
            self.original_df = self.df.copy()
            self.file_path = fp
            self.refresh_view(); self._update_combos()
            r, c = self.df.shape
            name = os.path.basename(fp)
            self.info_lbl.config(text=f"{name}  |  {r:,} rows × {c} cols")
            self.file_lbl.config(text=f" {name}")
            self._set_status(f"Loaded: {name}  ({r:,} rows, {c} cols)")
            self.auto_detect()
        except Exception as e:
            messagebox.showerror("Load Error", str(e))

    def refresh_view(self):
        if self.df is not None: self._load_tree(self.tree, self.df)

    def save_data(self):
        if not self._guard(): return
        fp = filedialog.asksaveasfilename(defaultextension=".csv",
             filetypes=[("CSV","*.csv"),("Excel","*.xlsx")])
        if not fp: return
        try:
            if fp.endswith(".xlsx"): self.df.to_excel(fp, index=False)
            else: self.df.to_csv(fp, index=False)
            self._set_status(f" Saved: {os.path.basename(fp)}")
            messagebox.showinfo("Saved", f"Data saved to:\n{fp}")
        except Exception as e:
            messagebox.showerror("Save Error", str(e))

    def undo(self):
        if self.history:
            self.df = self.history.pop()
            self.refresh_view(); self._update_combos()
            self._set_status(" Undo successful")
        else:
            messagebox.showinfo("Undo", "Nothing to undo.")

    # ════════════════════════
    # CLEANING
    # ═══════════════════════
    def _drop_missing(self, axis):
        if not self._guard(): return
        self._save_snapshot()
        before = self.df.shape
        self.df = self.df.dropna(axis=0 if axis=="rows" else 1)
        removed = before[0] - self.df.shape[0] if axis=="rows" else before[1] - self.df.shape[1]
        self.refresh_view(); self._update_combos()
        self._set_status(f" Dropped {removed} {'rows' if axis=='rows' else 'columns'} with missing values")

    def fill_missing(self):
        if not self._guard(): return
        self._save_snapshot()
        method = self.fill_method.get()
        filled = 0
        for col in self.df.select_dtypes(include=[np.number]).columns:
            n = self.df[col].isnull().sum()
            if n == 0: continue
            if method == "mean":    self.df[col].fillna(self.df[col].mean(), inplace=True)
            elif method == "median":self.df[col].fillna(self.df[col].median(), inplace=True)
            elif method == "mode":
                m = self.df[col].mode()
                if len(m): self.df[col].fillna(m[0], inplace=True)
            elif method == "0":     self.df[col].fillna(0, inplace=True)
            else:
                try: self.df[col].fillna(float(self.custom_val.get()), inplace=True)
                except: self.df[col].fillna(0, inplace=True)
            filled += n
        self.refresh_view()
        self._set_status(f" Filled {filled} missing values using '{method}'")
        messagebox.showinfo("Done", f"Filled {filled} missing values using '{method}'")

    def remove_duplicates(self):
        if not self._guard(): return
        self._save_snapshot()
        before = len(self.df)
        self.df.drop_duplicates(inplace=True)
        self.refresh_view()
        self._set_status(f" Removed {before - len(self.df)} duplicate rows")

    def show_duplicates(self):
        if not self._guard(): return
        dups = self.df[self.df.duplicated(keep=False)]
        if dups.empty:
            messagebox.showinfo("Duplicates", "No duplicate rows found."); return
        w = tk.Toplevel(self.root); w.title("Duplicate Rows"); w.geometry("800x400")
        w.configure(bg=CLR["bg"])
        t = ttk.Treeview(w, show="headings"); t.pack(fill="both", expand=True, padx=10, pady=10)
        self._load_tree(t, dups)
        tk.Label(w, text=f"{len(dups)} duplicate rows", bg=CLR["bg"], fg=CLR["muted"],
                 font=("Segoe UI",10)).pack(pady=4)

    def clean_col_names(self):
        if not self._guard(): return
        self._save_snapshot()
        self.df.columns = (self.df.columns.str.lower().str.strip()
                           .str.replace(r'[^a-z0-9]+', '_', regex=True).str.strip('_'))
        self.refresh_view(); self._update_combos()
        self._set_status(" Column names cleaned and standardized")

    def trim_whitespace(self):
        if not self._guard(): return
        self._save_snapshot()
        for c in self.df.select_dtypes(include="object").columns:
            self.df[c] = self.df[c].str.strip()
        self.refresh_view()
        self._set_status(" Trimmed whitespace from all text columns")

    def auto_detect(self):
        if not self._guard(): return
        issues = []
        miss = self.df.isnull().sum()
        for c, n in miss[miss > 0].items():
            issues.append(f"  '{c}': {n} missing values ({n/len(self.df)*100:.1f}%)")
        dups = self.df.duplicated().sum()
        if dups: issues.append(f"  {dups} duplicate rows found")
        for c in self.df.select_dtypes(include="object").columns:
            try:
                pd.to_numeric(self.df[c].dropna())
                issues.append(f"  '{c}' looks numeric but stored as text")
            except: pass
        for c in self.df.select_dtypes(include=[np.number]).columns:
            q1, q3 = self.df[c].quantile([0.25, 0.75])
            iqr = q3 - q1
            out = ((self.df[c] < q1 - 1.5*iqr) | (self.df[c] > q3 + 1.5*iqr)).sum()
            if out: issues.append(f"  '{c}': {out} potential outliers")
        if issues:
            messagebox.showwarning("Data Quality Issues", "\n".join(issues))
            self._set_status(f"🔧 {len(issues)} data quality issues detected")
        else:
            messagebox.showinfo("Data Quality", "No issues detected!");
            self._set_status(" No data quality issues found")

    def convert_dtype(self):
        if not self._guard(): return
        col, dtype = self.conv_col.get(), self.conv_type.get()
        if not col: messagebox.showwarning("Select Column", "Choose a column to convert."); return
        self._save_snapshot()
        try:
            if dtype == "int":      self.df[col] = pd.to_numeric(self.df[col],
                                                                 errors="coerce").fillna(0).astype(int)
            elif dtype == "float":  self.df[col] = pd.to_numeric(self.df[col],
                                                                 errors="coerce")
            elif dtype == "str":    self.df[col] = self.df[col].astype(str)
            elif dtype == "datetime": self.df[col] = pd.to_datetime(self.df[col], errors="coerce")
            elif dtype == "category": self.df[col] = self.df[col].astype("category")
            self.refresh_view()
            self._set_status(f" Converted '{col}' to {dtype}")
        except Exception as e:
            messagebox.showerror("Conversion Error", str(e))

    # ════════════════
    # ANALYSIS
    # ════════════════
    def _write(self, text):
        self.stats_text.delete("1.0","end"); self.stats_text.insert("end", text)

    def full_report(self):
        if not self._guard(): return
        r, c = self.df.shape
        miss = self.df.isnull().sum().sum()
        dups = self.df.duplicated().sum()
        out = f"""{'='*60}
  FULL DATA REPORT  —  {datetime.now().strftime('%Y-%m-%d %H:%M')}
{'='*60}
  Rows        : {r:,}
  Columns     : {c}
  Missing     : {miss:,}  ({miss/(r*c)*100:.2f}%)
  Duplicates  : {dups}
  Memory      : {self.df.memory_usage(deep=True).sum() / 1024:.1f} KB

{'─'*60}
COLUMN OVERVIEW
{'─'*60}
{'Column':<20} {'Type':<12} {'Missing':>8} {'Unique':>8}
{'─'*60}
"""
        for col in self.df.columns:
            out += (f"{col:<20} {str(self.df[col].dtype):<12}"
                    f" {self.df[col].isnull().sum():>8} {self.df[col].nunique():>8}\n")

        num = self.df.select_dtypes(include=[np.number])
        if not num.empty:
            out += f"\n{'─'*60}\nNUMERIC STATISTICS\n{'─'*60}\n"
            out += num.describe().round(2).to_string()

        self._write(out)
        self._set_status(" Full report generated")

    def numeric_stats(self):
        if not self._guard(): return
        num = self.df.select_dtypes(include=[np.number])
        if num.empty: messagebox.showinfo("No Numeric",
                                          "No numeric columns found."); return
        self._write(num.describe().round(4).to_string())
        self._set_status(" Numeric statistics displayed")

    def cat_summary(self):
        if not self._guard(): return
        cats = self.df.select_dtypes(include=["object","category"])
        if cats.empty: messagebox.showinfo("No Categorical",
                                           "No categorical columns found."); return
        out = f"CATEGORICAL SUMMARY\n{'='*50}\n"
        for c in cats.columns:
            vc = self.df[c].value_counts().head(5)
            out += f"\n{c}  (top 5)\n"
            for v, n in vc.items():
                out += f"  {str(v):<22} {n:>5}  ({n/len(self.df)*100:.1f}%)\n"
        self._write(out)
        self._set_status(" Categorical summary displayed")

    def export_report(self):
        if not self._guard(): return
        fp = filedialog.asksaveasfilename(defaultextension=".txt",
             filetypes=[("Text","*.txt"),("CSV","*.csv")])
        if not fp: return
        self.full_report()
        with open(fp, "w", encoding="utf-8") as f:
            f.write(self.stats_text.get("1.0","end"))
        self._set_status(f" Report exported: {os.path.basename(fp)}")
        messagebox.showinfo("Exported", f"Report saved to:\n{fp}")

    # ════════════════════
    # FILTER / SEARCH
    # ════════════════════
    def quick_find(self):
        if not self._guard(): return
        term = self.qsearch.get().strip().lower()
        if not term: return
        mask = pd.Series(False, index=self.df.index)
        for c in self.df.columns:
            mask |= self.df[c].astype(str).str.lower().str.contains(term, na=False)
        self._set_status(f" Found {mask.sum()} rows matching '{term}'")

    def _build_mask(self, col, op, val):
        s = self.df[col].astype(str)
        try:
            num = pd.to_numeric(self.df[col], errors="coerce")
            is_num = not num.isna().all()
        except: is_num = False
        if op == "contains":     return s.str.lower().str.contains(val.lower(), na=False)
        if op == "not contains": return ~s.str.lower().str.contains(val.lower(), na=False)
        if is_num:
            n = float(val) if val else 0
            if op == "==":  return num == n
            if op == ">":   return num > n
            if op == "<":   return num < n
            if op == ">=":  return num >= n
            if op == "<=":  return num <= n
        return s == val

    def apply_filter(self):
        if not self._guard(): return
        col1, op1, val1 = self.fcol1.get(), self.fop1.get(), self.fval1.get()
        if not col1 or not val1: messagebox.showwarning("Filter",
                                            "Fill in Column and Value for Condition 1."); return
        mask = self._build_mask(col1, op1, val1)
        col2, val2 = self.fcol2.get(), self.fval2.get()
        if col2 and val2:
            m2 = self._build_mask(col2, self.fop2.get(), val2)
            mask = (mask & m2) if self.logic.get() == "AND" else (mask | m2)
        result = self.df[mask]
        self._load_tree(self.res_tree, result)
        self.res_lbl.config(text=f"{len(result)} rows matched")
        self._set_status(f" Filter applied: {len(result)} rows matched")

    def reset_filter(self):
        if not self._guard(): return
        self._load_tree(self.res_tree, self.df)
        self.res_lbl.config(text=f"{len(self.df)} rows (all data)")
        self._set_status(" Filter reset — showing all rows")

    def search_data(self):
        if not self._guard(): return
        term = self.search_term.get().strip()
        col  = self.search_col.get()
        if not term: messagebox.showwarning("Search", "Enter a search term."); return
        if col and col != "All Columns":
            cols = [col]
        else:
            cols = list(self.df.columns)
        mask = pd.Series(False, index=self.df.index)
        for c in cols:
            if self.case_sens.get():
                mask |= self.df[c].astype(str).str.contains(term, na=False)
            else:
                mask |= self.df[c].astype(str).str.lower().str.contains(term.lower(), na=False)
        result = self.df[mask]
        self._load_tree(self.res_tree, result)
        self.res_lbl.config(text=f"{len(result)} rows matched")
        self._set_status(f"🔍 Search '{term}': {len(result)} matches")

    # ════════════════════
    # VISUALIZATION
    # ════════════════════
    def generate_chart(self):
        if not self._guard(): return
        ctype = self.chart_type.get()
        cx, cy = self.vcol_x.get(), self.vcol_y.get()
        if not cx: messagebox.showwarning("Chart", "Select an X column."); return

        if self._canvas_widget:
            self._canvas_widget.get_tk_widget().destroy()

        fig, ax = plt.subplots(figsize=(9, 5), facecolor=CLR["card"])
        ax.set_facecolor(CLR["bg"])
        palette = ["#3F83F8","#0E9F6E","#FF5A1F","#9061F9","#F59E0B"]

        try:
            if ctype == "Histogram":
                self.df[cx].dropna().plot.hist(ax=ax, color=palette[0], edgecolor="white", bins=20)
            elif ctype == "Bar Chart":
                vc = self.df[cx].value_counts().head(15)
                vc.plot.bar(ax=ax, color=palette[:len(vc)], edgecolor="white")
                plt.xticks(rotation=35, ha="right")
            elif ctype == "Box Plot":
                cols = [c for c in ([cx, cy] if cy else [cx]) if c in self.df.columns]
                self.df[cols].dropna().plot.box(ax=ax, color=dict(boxes=palette[0],
                    whiskers=palette[1], caps=palette[2], medians=palette[3]))
            elif ctype == "Line Chart":
                if cy and cy in self.df.columns:
                    ax.plot(self.df[cx].values, self.df[cy].values, color=palette[0], linewidth=2)
                    ax.set_xlabel(cx); ax.set_ylabel(cy)
                else:
                    self.df[cx].reset_index(drop=True).plot(ax=ax, color=palette[0])
            elif ctype == "Scatter Plot":
                if not cy: messagebox.showwarning("Scatter", "Select a Y column.");
                plt.close(fig); return
                ax.scatter(self.df[cx], self.df[cy], color=palette[0], alpha=0.7, edgecolors="white")
                ax.set_xlabel(cx); ax.set_ylabel(cy)

            ax.set_title(f"{ctype}  —  {cx}", fontsize=13, fontweight="bold", color=CLR["header"])
            fig.tight_layout()

            self._canvas_widget = FigureCanvasTkAgg(fig, self.chart_frame)
            self._canvas_widget.draw()
            self._canvas_widget.get_tk_widget().pack(fill="both", expand=True)
            self._set_status(f" Generated {ctype} for '{cx}'")
        except Exception as e:
            plt.close(fig)
            messagebox.showerror("Chart Error", str(e))

    def save_chart(self):
        if self._canvas_widget is None:
            messagebox.showinfo("No Chart", "Generate a chart first."); return
        fp = filedialog.asksaveasfilename(defaultextension=".png",
             filetypes=[("PNG","*.png"),("JPEG","*.jpg"),("PDF","*.pdf")])
        if fp:
            self._canvas_widget.figure.savefig(fp, dpi=150, bbox_inches="tight")
            self._set_status(f" Chart saved: {os.path.basename(fp)}")
            messagebox.showinfo("Saved", f"Chart saved to:\n{fp}")


# ─── Main ────────────────
if __name__ == "__main__":
    root = tk.Tk()
    app = ExcelAnalyzer(root)
    root.mainloop()