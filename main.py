import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
from matplotlib.patches import Patch
from matplotlib.lines import Line2D
import os
import warnings
from datetime import datetime
warnings.filterwarnings('ignore')

# ─────────────────────────────────────────────
#  Data Functions
# ─────────────────────────────────────────────

def load_file(path):
    file_ext = os.path.splitext(path)[1].lower()
    if file_ext == '.xlsx':
        return pd.read_excel(path)
    elif file_ext == '.csv':
        return pd.read_csv(path)
    else:
        raise ValueError(f"Unsupported file type: {file_ext}")

def standardize_columns(df):
    df.columns = (df.columns.str.strip().str.lower().str.replace(r'\s+', '_', regex=True).str.replace(r'[^a-z0-9_]', '', regex=True))
    return df

def remove_duplicates(df):
    before = len(df)
    df = df.drop_duplicates()
    return df, before - len(df)

def fill_missing(df, strategy='mean'):
    for col in df.select_dtypes(include=np.number).columns:
        if strategy == 'mean':
            df[col] = df[col].fillna(df[col].mean())
        elif strategy == 'median':
            df[col] = df[col].fillna(df[col].median())
        else:
            df[col] = df[col].fillna(0)
    df = df.fillna('Unknown')
    return df

def drop_missing(df, axis=0):
    before = df.shape
    df = df.dropna(axis=axis)
    return df, before

def get_summary(df):
    lines = []
    lines.append(f"Total Records : {len(df)}")
    lines.append(f"Total Columns : {len(df.columns)}")
    lines.append(f"Columns       : {', '.join(df.columns)}\n")
    num_df = df.select_dtypes(include=np.number)
    if not num_df.empty:
        lines.append("── Numeric Summary ──")
        lines.append(num_df.describe().to_string())
    missing = df.isnull().sum()
    if missing.any():
        lines.append("\n── Missing Values ──")
        lines.append(missing[missing > 0].to_string())
    lines.append(f"\nDuplicate rows: {df.duplicated().sum()}")
    return '\n'.join(lines)

def filter_data(df, column, value, case_sensitive=False):
    if column not in df.columns:
        raise KeyError(f"Column '{column}' not found.")
    col = df[column]
    if col.dtype == object:
        if not case_sensitive:
            return df[col.str.lower().str.contains(value.lower(), na=False)]
        return df[col.str.contains(value, na=False)]
    try:
        return df[col == float(value)]
    except ValueError:
        return df[col.astype(str) == value]

def group_summary(df, column):
    if column not in df.columns:
        raise KeyError(f"Column '{column}' not found.")
    num_cols = df.select_dtypes(include=np.number).columns.tolist()
    if not num_cols:
        return df.groupby(column).size().reset_index(name='count').to_string()
    return df.groupby(column)[num_cols].mean().round(2).to_string()

def save_output(df, path):
    ext = os.path.splitext(path)[1].lower()
    if ext == '.csv':
        df.to_csv(path, index=False)
    else:
        df.to_excel(path, index=False)

def save_report(df, path):
    with open(path, 'w', encoding='utf-8') as f:
        f.write("=== DATA ANALYSIS REPORT ===\n\n")
        f.write(get_summary(df))
        f.write("\n\n=== FIRST 10 ROWS ===\n")
        f.write(df.head(10).to_string())

# ─────────────────────────────────────────────
#  Creating GUI
# ─────────────────────────────────────────────

class App(tk.Tk):
    # Rich colour palette used across all charts
    PALETTE = [
        '#ff6b6b', '#ffd93d', '#6bcb77', '#4d96ff', '#c77dff',
        '#ff9f43', '#00d2d3', '#ff6b81', '#a29bfe', '#55efc4',
        '#fdcb6e', '#e17055', '#74b9ff', '#fd79a8', '#b2bec3',
    ]

    def __init__(self):
        super().__init__()
        self.title("Excel Data Cleaning & Analysis Tool")
        self.geometry("1150x740")
        self.configure(bg="#1e1e2e")

        self.df = None
        self.original_df = None
        self.history = []   # list of {time, event, detail}

        self._build_ui()

    # ── Shared functions ──────────────────────────

    def _ts(self):
        return datetime.now().strftime("%Y-%m-%d  %H:%M:%S")

    def _add_history(self, event, detail=""):
        self.history.append({"time": self._ts(), "event": event, "detail": detail})

    def _sep(self, label=None):
        if label:
            tk.Label(self.content, text=label, bg="#1e1e2e",
                     fg="#6c7086", font=("Segoe UI", 8)).pack(anchor='w', padx=14, pady=(4, 0))
        ttk.Separator(self.content, orient='horizontal').pack(fill=tk.X, padx=14, pady=(2, 6))

    def _section_header(self, text):
        tk.Label(self.content, text=text, bg="#1e1e2e",
                 fg="#89b4fa", font=("Segoe UI", 13, "bold")).pack(anchor='w', padx=14, pady=(12, 4))
        self._sep()

    def _flat_btn(self, parent, text, cmd, bg="#313244", fg="#cdd6f4", **kw):
        return tk.Button(parent, text=text, command=cmd, bg=bg, fg=fg, relief=tk.FLAT, padx=10, pady=6, cursor="hand2",
                         font=("Segoe UI", 9), activebackground="#45475a",activeforeground="#cdd6f4", **kw)

    def _clear_content(self):
        for w in self.content.winfo_children():
            w.destroy()

    def _make_console(self, label=""):
        if label:
            tk.Label(self.content, text=label, bg="#1e1e2e",
                     fg="#6c7086", font=("Segoe UI", 8)).pack(anchor='w', padx=14, pady=(2, 0))
        frame = tk.Frame(self.content, bg="#1e1e2e")
        frame.pack(fill=tk.BOTH, expand=True, padx=12, pady=(0, 8))
        self.console = scrolledtext.ScrolledText(frame, bg="#11111b", fg="#cdd6f4", font=("Consolas", 9),
                state='disabled', relief=tk.FLAT, borderwidth=0, highlightthickness=1, highlightbackground="#313244")
        self.console.pack(fill=tk.BOTH, expand=True)

    def _log(self, text):
        self.console.configure(state='normal')
        self.console.insert(tk.END, text + '\n')
        self.console.see(tk.END)
        self.console.configure(state='disabled')

    def _require_data(self):
        if self.df is None:
            messagebox.showwarning("No Data", "Please load a file first.")
            return False
        return True

    def _welcome_screen(self):
        self._clear_content()
        tk.Label(self.content, text="Welcome!\nLoad an Excel or CSV file to get started.",
                 bg="#1e1e2e", fg="#a6adc8", font=("Segoe UI", 12), justify=tk.CENTER).pack(expand=True)

    # ── Sidebar / Layout ────────────────────────

    def _build_ui(self):
        sidebar = tk.Frame(self, bg="#181825", width=212)
        sidebar.pack(side=tk.LEFT, fill=tk.Y)
        sidebar.pack_propagate(False)

        tk.Label(sidebar, text="📊 Excel Tool", bg="#181825",
                 fg="#cdd6f4", font=("Segoe UI", 13, "bold")).pack(pady=(20, 6))
        ttk.Separator(sidebar, orient='horizontal').pack(fill=tk.X, padx=12, pady=(0, 8))

        menu_items = [
            ("📂  Load File", self.load_file_dialog),
            ("🧹  Clean Data", self.show_clean_panel),
            ("📈  Analyze", self.show_analysis_panel),
            ("🔍  Filter / Search", self.show_filter_panel),
            ("💾  Save Output", self.show_save_panel),
            ("📊  Visualize", self.show_chart_panel),
            ("🕘  History", self.show_history_panel),
        ]
        for label, cmd in menu_items:
            btn = tk.Button(sidebar, text=label, command=cmd, bg="#313244", fg="#cdd6f4",
                            relief=tk.FLAT, anchor='w', padx=14, font=("Segoe UI", 10),
                              cursor="hand2", activebackground="#45475a", activeforeground="#cdd6f4")
            btn.pack(fill=tk.X, padx=10, pady=2)

        self.status_var = tk.StringVar(value="No file loaded")
        ttk.Separator(sidebar, orient='horizontal').pack(fill=tk.X, padx=12, pady=(12, 4))
        tk.Label(sidebar, textvariable=self.status_var, bg="#181825", fg="#6c7086", font=("Segoe UI", 8),
                wraplength=186, justify=tk.LEFT).pack(side=tk.BOTTOM, padx=10, pady=10)

        self.content = tk.Frame(self, bg="#1e1e2e")
        self.content.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        self._welcome_screen()

    # ── Load ────────────────────────────────────

    def load_file_dialog(self):
        path = filedialog.askopenfilename(
            filetypes=[("Excel/CSV", "*.xlsx *.csv"), ("All", "*.*")])
        if not path:
            return
        try:
            self.df = load_file(path)
            self.original_df = self.df.copy()
            fname = os.path.basename(path)
            self.status_var.set(f"✅ {fname}\n{len(self.df)} rows × {len(self.df.columns)} cols")
            self._add_history("📂 File Loaded",
                              f"{fname}  ({len(self.df)} rows, {len(self.df.columns)} cols)")
            self._show_dataframe_view()
        except Exception as e:
            messagebox.showerror("Load Error", str(e))

    def _show_dataframe_view(self):
        self._clear_content()
        self._section_header("Data Preview")

        frame = tk.Frame(self.content, bg="#1e1e2e")
        frame.pack(fill=tk.BOTH, expand=True, padx=12, pady=(0, 10))

        cols = list(self.df.columns)
        style = ttk.Style()
        style.theme_use('clam')
        style.configure("Treeview", background="#181825", foreground="#cdd6f4",
                        fieldbackground="#181825", rowheight=24)
        style.configure("Treeview.Heading", background="#313244", foreground="#89b4fa")

        tree = ttk.Treeview(frame, columns=cols, show='headings', height=20)
        for col in cols:
            tree.heading(col, text=col)
            tree.column(col, width=max(80, len(col) * 10), anchor='w')
        for _, row in self.df.head(200).iterrows():
            tree.insert('', tk.END, values=list(row))

        vsb = ttk.Scrollbar(frame, orient="vertical",   command=tree.yview)
        hsb = ttk.Scrollbar(frame, orient="horizontal", command=tree.xview)
        tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        vsb.pack(side=tk.RIGHT, fill=tk.Y)
        hsb.pack(side=tk.BOTTOM, fill=tk.X)
        tree.pack(fill=tk.BOTH, expand=True)

    # ── Clean ────────────────────────────────────

    def show_clean_panel(self):
        if not self._require_data():
            return
        self._clear_content()
        self._section_header("🧹 Data Cleaning")

        ops = tk.Frame(self.content, bg="#1e1e2e")
        ops.pack(fill=tk.X, padx=14, pady=(0, 4))
        self._flat_btn(ops, "Standardize Column Names",
                       self._do_std_cols).pack(side=tk.LEFT, padx=4)
        self._flat_btn(ops, "Remove Duplicates",
                       self._do_remove_dupes).pack(side=tk.LEFT, padx=4)

        self._sep("Missing Values")
        mv = tk.Frame(self.content, bg="#1e1e2e")
        mv.pack(fill=tk.X, padx=14, pady=(0, 6))
        self.fill_strategy = tk.StringVar(value='mean')
        for val, lbl in [('mean', 'Fill (Mean)'),
                         ('median', 'Fill (Median)'),
                         ('zero',   'Fill (Zero/Unknown)')]:
            tk.Radiobutton(mv, text=lbl, variable=self.fill_strategy, value=val, bg="#1e1e2e", fg="#cdd6f4",
                             selectcolor="#313244", activebackground="#1e1e2e").pack(side=tk.LEFT, padx=6)
        self._flat_btn(mv, "Apply Fill",     self._do_fill).pack(side=tk.LEFT, padx=6)
        self._flat_btn(mv, "Drop Null Rows", self._do_drop_rows).pack(side=tk.LEFT, padx=4)
        self._flat_btn(mv, "Drop Null Cols", self._do_drop_cols).pack(side=tk.LEFT, padx=4)

        self._sep()
        self._flat_btn(self.content, "🔄 Reset to Original",
                       self._reset_data, bg="#f38ba8", fg="#1e1e2e").pack(anchor='w', padx=14, pady=(0, 6))
        self._sep("Operation Log")
        self._make_console()
        self._log("Ready. Choose a cleaning operation above.")

    def _do_std_cols(self):
        old = list(self.df.columns)
        self.df = standardize_columns(self.df)
        self._log(f"Columns renamed:\n  Before: {old}\n  After : {list(self.df.columns)}")
        self._add_history("🧹 Standardize Columns", f"{len(old)} columns renamed")

    def _do_remove_dupes(self):
        self.df, removed = remove_duplicates(self.df)
        self._log(f"Removed {removed} duplicate row(s). Remaining: {len(self.df)}")
        self._add_history("🧹 Remove Duplicates", f"{removed} rows removed")

    def _do_fill(self):
        self.df = fill_missing(self.df, self.fill_strategy.get())
        self._log(f"Missing values filled — strategy: {self.fill_strategy.get()}")
        self._add_history("🧹 Fill Missing", f"strategy = {self.fill_strategy.get()}")

    def _do_drop_rows(self):
        self.df, before = drop_missing(self.df, axis=0)
        self._log(f"Dropped rows with nulls: {before[0]} → {len(self.df)} rows")
        self._add_history("🧹 Drop Null Rows", f"{before[0] - len(self.df)} rows dropped")

    def _do_drop_cols(self):
        self.df, before = drop_missing(self.df, axis=1)
        self._log(f"Dropped cols with nulls: {before[1]} → {len(self.df.columns)} columns")
        self._add_history("🧹 Drop Null Cols", f"{before[1] - len(self.df.columns)} cols dropped")

    def _reset_data(self):
        self.df = self.original_df.copy()
        self._log("Data reset to original.")
        self._add_history("🔄 Data Reset", "Reverted to originally loaded file")

    # ── Analyze ──────────────────────────────────

    def show_analysis_panel(self):
        if not self._require_data():
            return
        self._clear_content()
        self._section_header("📈 Analysis")

        grp = tk.Frame(self.content, bg="#1e1e2e")
        grp.pack(fill=tk.X, padx=14, pady=(0, 4))
        tk.Label(grp, text="Group by:", bg="#1e1e2e", fg="#a6adc8", font=("Segoe UI", 9)).pack(side=tk.LEFT)
        self.group_col = ttk.Combobox(grp, values=list(self.df.columns), width=22)
        self.group_col.pack(side=tk.LEFT, padx=6)
        self._flat_btn(grp, "Group", self._do_group).pack(side=tk.LEFT)
        self._flat_btn(grp, "Full Summary", self._do_summary).pack(side=tk.LEFT, padx=6)

        self._sep("Summary Output")
        self._make_console()
        self._do_summary()

    def _do_summary(self):
        self._log(get_summary(self.df))
        self._add_history("📈 Analysis Summary", f"{len(self.df)} rows analysed")

    def _do_group(self):
        col = self.group_col.get()
        if not col:
            messagebox.showwarning("", "Pick a column first."); return
        try:
            result = group_summary(self.df, col)
            self._log(f"\n── Group by '{col}' ──\n{result}")
            self._add_history("📈 Group By", f"column = {col}")
        except KeyError as e:
            messagebox.showerror("Error", str(e))

    # ── Filter ───────────────────────────────────

    def show_filter_panel(self):
        if not self._require_data():
            return
        self._clear_content()
        self._section_header("🔍 Filter / Search")

        ctrl = tk.Frame(self.content, bg="#1e1e2e")
        ctrl.pack(fill=tk.X, padx=14, pady=(0, 4))

        tk.Label(ctrl, text="Column:", bg="#1e1e2e", fg="#a6adc8",
                 font=("Segoe UI", 9)).grid(row=0, column=0, sticky='w')
        self.filter_col = ttk.Combobox(ctrl, values=list(self.df.columns), width=18)
        self.filter_col.grid(row=0, column=1, padx=4)

        tk.Label(ctrl, text="Value:", bg="#1e1e2e", fg="#a6adc8",
                 font=("Segoe UI", 9)).grid(row=0, column=2, sticky='w', padx=(10, 0))
        self.filter_val = tk.Entry(ctrl, bg="#313244", fg="#cdd6f4", insertbackground='white', width=22)
        self.filter_val.grid(row=0, column=3, padx=4)

        self.case_var = tk.BooleanVar(value=False)
        tk.Checkbutton(ctrl, text="Case sensitive", variable=self.case_var, bg="#1e1e2e",
                        fg="#a6adc8", selectcolor="#313244", activebackground="#1e1e2e").grid(row=0, column=4, padx=6)
        self._flat_btn(ctrl, "Filter", self._do_filter).grid(row=0, column=5, padx=4)
        self._flat_btn(ctrl, "Apply to Dataset", self._apply_filter,
                       bg="#a6e3a1", fg="#1e1e2e").grid(row=0, column=6, padx=4)

        self._filtered_df = None
        self._sep("Filter Results")
        self._make_console()
        self._log("Enter a column and value to filter.")

    def _do_filter(self):
        col = self.filter_col.get()
        val = self.filter_val.get()
        if not col or not val:
            messagebox.showwarning("", "Fill both column and value."); return
        try:
            self._filtered_df = filter_data(self.df, col, val, self.case_var.get())
            self._log(f"Found {len(self._filtered_df)} matching row(s):\n"
                      f"{self._filtered_df.head(20).to_string()}")
            self._add_history("🔍 Filter",
                              f"{col} contains '{val}' → {len(self._filtered_df)} rows")
        except Exception as e:
            messagebox.showerror("Error", str(e))

    def _apply_filter(self):
        if self._filtered_df is None:
            messagebox.showinfo("", "Run a filter first."); return
        self.df = self._filtered_df.copy()
        self.status_var.set(f"Filtered: {len(self.df)} rows")
        self._log(f"Dataset updated to {len(self.df)} filtered rows.")
        self._add_history("🔍 Filter Applied", f"Dataset trimmed to {len(self.df)} rows")

    # ── Save ─────────────────────────────────────

    def show_save_panel(self):
        if not self._require_data():
            return
        self._clear_content()
        self._section_header("💾 Save Output")

        tk.Label(self.content,
                 text="Export your cleaned data or generate a summary report.",
                 bg="#1e1e2e", fg="#a6adc8",
                 font=("Segoe UI", 9)).pack(anchor='w', padx=14, pady=(0, 8))

        def save_data():
            path = filedialog.asksaveasfilename(
                defaultextension=".xlsx",
                filetypes=[("Excel", "*.xlsx"), ("CSV", "*.csv")])
            if path:
                try:
                    save_output(self.df, path)
                    self._add_history("💾 Data Saved", os.path.basename(path))
                    messagebox.showinfo("Saved", f"Data saved to:\n{path}")
                except Exception as e:
                    messagebox.showerror("Error", str(e))

        def save_rep():
            path = filedialog.asksaveasfilename(
                defaultextension=".txt",
                filetypes=[("Text", "*.txt"), ("CSV", "*.csv")])
            if path:
                try:
                    save_report(self.df, path)
                    self._add_history("📄 Report Saved", os.path.basename(path))
                    messagebox.showinfo("Saved", f"Report saved to:\n{path}")
                except Exception as e:
                    messagebox.showerror("Error", str(e))

        for icon, title, subtitle, cmd, colour in [
            ("📊", "Save Cleaned Data",   "Export as .xlsx or .csv",        save_data, "#89b4fa"),
            ("📄", "Save Summary Report", "Export full stats report as .txt", save_rep, "#a6e3a1"),
        ]:
            card = tk.Frame(self.content, bg="#313244", padx=16, pady=12)
            card.pack(fill=tk.X, padx=14, pady=4)
            tk.Label(card, text=f"{icon}  {title}", bg="#313244", 
                     fg=colour, font=("Segoe UI", 11, "bold")).pack(anchor='w')
            tk.Label(card, text=subtitle, bg="#313244",
                     fg="#a6adc8", font=("Segoe UI", 9)).pack(anchor='w', pady=(2, 6))
            self._flat_btn(card, "Choose path & save", cmd,
                           bg="#45475a").pack(anchor='w')

    # ── Visualize ────────────────────────────────

    def _styled_fig(self, w=9, h=4.6):
        fig, ax = plt.subplots(figsize=(w, h), facecolor='#11111b')
        ax.set_facecolor('#1e1e2e')
        ax.tick_params(colors='#cdd6f4', labelsize=9)
        ax.xaxis.label.set_color('#a6adc8')
        ax.yaxis.label.set_color('#a6adc8')
        for spine in ax.spines.values():
            spine.set_edgecolor('#313244')
        ax.grid(color='#313244', linestyle='--', linewidth=0.5, alpha=0.7)
        ax.set_axisbelow(True)
        return fig, ax

    def show_chart_panel(self):
        if not self._require_data():
            return
        self._clear_content()
        self._section_header("📊 Visualize")

        ctrl = tk.Frame(self.content, bg="#1e1e2e")
        ctrl.pack(fill=tk.X, padx=14, pady=(0, 4))

        num_cols = list(self.df.select_dtypes(include=np.number).columns)
        cat_cols = list(self.df.select_dtypes(include='object').columns)

        tk.Label(ctrl, text="Column:", bg="#1e1e2e", fg="#a6adc8",
                 font=("Segoe UI", 9)).grid(row=0, column=0, sticky='w')
        self.chart_col = ttk.Combobox(ctrl, values=num_cols + cat_cols, width=22)
        if num_cols:
            self.chart_col.set(num_cols[0])
        self.chart_col.grid(row=0, column=1, padx=6)

        tk.Label(ctrl, text="Chart type:", bg="#1e1e2e", fg="#a6adc8",
                 font=("Segoe UI", 9)).grid(row=0, column=2, sticky='w', padx=(10, 0))
        self.chart_type = ttk.Combobox(ctrl,
            values=['Histogram', 'Bar', 'Horizontal Bar', 'Pie', 'Donut', 'Box', 'Line'],
            width=16)
        self.chart_type.set('Histogram')
        self.chart_type.grid(row=0, column=3, padx=6)

        self._flat_btn(ctrl, "  ▶  Plot  ", self._do_plot,
                       bg="#cba6f7", fg="#1e1e2e").grid(row=0, column=4, padx=10)

        self._sep("Chart Area")
        self.chart_frame = tk.Frame(self.content, bg="#1e1e2e")
        self.chart_frame.pack(fill=tk.BOTH, expand=True, padx=14, pady=(0, 8))

    def _do_plot(self):
        col  = self.chart_col.get()
        kind = self.chart_type.get()
        if not col:
            return

        for w in self.chart_frame.winfo_children():
            w.destroy()

        try:
            fig, ax = self._styled_fig()
            data = self.df[col].dropna()
            P = self.PALETTE

            # ── Histogram ──────────────────────────
            if kind == 'Histogram':
                n, bins, patches = ax.hist(data, bins=20, edgecolor='#11111b', linewidth=0.6)
                for i, patch in enumerate(patches):
                    patch.set_facecolor(P[i % len(P)])
                lo, hi = float(data.min()), float(data.max())
                mid = (lo + hi) / 2
                handles = [
                    Patch(color=P[0],  label=f'Low  (≤ {mid:.1f})'),
                    Patch(color=P[10], label=f'High (> {mid:.1f})'),
                ]
                ax.legend(handles=handles, facecolor='#313244', edgecolor='#45475a',
                           labelcolor='#cdd6f4', fontsize=8, title="Value Range", title_fontsize=8)
                ax.set_xlabel(col); ax.set_ylabel("Frequency")

            # ── Bar / Horizontal Bar ────────────────
            elif kind in ('Bar', 'Horizontal Bar'):
                counts = data.value_counts().head(15)
                colors = [P[i % len(P)] for i in range(len(counts))]
                if kind == 'Bar':
                    bars = ax.bar(range(len(counts)), counts.values,
                                  color=colors, edgecolor='#11111b', linewidth=0.6)
                    ax.set_xticks(range(len(counts)))
                    ax.set_xticklabels(counts.index, rotation=35, ha='right', fontsize=8)
                    ax.set_ylabel("Count")
                    for bar in bars:
                        ax.annotate(str(int(bar.get_height())),
                                    xy=(bar.get_x() + bar.get_width() / 2,
                                        bar.get_height() + 0.3),
                                    ha='center', va='bottom',
                                    color='#cdd6f4', fontsize=7)
                else:
                    bars = ax.barh(range(len(counts)), counts.values,
                                   color=colors, edgecolor='#11111b', linewidth=0.6)
                    ax.set_yticks(range(len(counts)))
                    ax.set_yticklabels(counts.index, fontsize=8)
                    ax.set_xlabel("Count")
                    for bar in bars:
                        ax.annotate(str(int(bar.get_width())),
                                    xy=(bar.get_width() + 0.3,
                                        bar.get_y() + bar.get_height() / 2),
                                    ha='left', va='center',
                                    color='#cdd6f4', fontsize=7)
                handles = [Patch(color=colors[i], label=str(counts.index[i]))
                           for i in range(len(counts))]
                ax.legend(handles=handles, facecolor='#313244',
                          edgecolor='#45475a', labelcolor='#cdd6f4',
                          fontsize=7, loc='upper right', ncol=2,
                          title="Categories", title_fontsize=8)

            # ── Pie / Donut ─────────────────────────
            elif kind in ('Pie', 'Donut'):
                counts = data.value_counts().head(10)
                colors = [P[i % len(P)] for i in range(len(counts))]
                wedge_props = {'linewidth': 1.5, 'edgecolor': '#11111b'}
                wedges, _, autotexts = ax.pie(
                    counts.values, labels=None,
                    colors=colors, autopct='%1.1f%%',
                    startangle=140, wedgeprops=wedge_props,
                    pctdistance=0.75)
                for t in autotexts:
                    t.set_color('#11111b')
                    t.set_fontsize(8)
                    t.set_fontweight('bold')
                if kind == 'Donut':
                    ax.add_artist(plt.Circle((0, 0), 0.45, color='#1e1e2e'))
                    ax.text(0, 0, f"{int(counts.sum()):,}\ntotal",
                            ha='center', va='center',
                            color='#cdd6f4', fontsize=9, fontweight='bold')
                ax.legend(
                    wedges,
                    [f"{lbl}  ({v:,})" for lbl, v in zip(counts.index, counts.values)],
                    loc='lower right', bbox_to_anchor=(1.35, 0.0),
                    facecolor='#313244', edgecolor='#45475a',
                    labelcolor='#cdd6f4', fontsize=8,
                    title="Legend", title_fontsize=8)

            # ── Box ─────────────────────────────────
            elif kind == 'Box':
                bp = ax.boxplot(data, patch_artist=True, notch=False, medianprops=dict(color='#f38ba8', linewidth=2.5),
                        whiskerprops=dict(color='#89b4fa', linewidth=1.5), capprops=dict(color='#89b4fa', linewidth=1.5),
                        flierprops=dict(marker='o', color='#f9e2af', markerfacecolor='#f9e2af', markersize=5))
                bp['boxes'][0].set_facecolor('#4d96ff')
                bp['boxes'][0].set_alpha(0.65)
                handles = [
                    Line2D([0], [0], color='#f38ba8', lw=2.5, label='Median'),
                    Patch(facecolor='#4d96ff', alpha=0.65, label='IQR (25th–75th %)'),
                    Line2D([0], [0], color='#89b4fa', lw=1.5, label='Whiskers (1.5×IQR)'),
                    Line2D([0], [0], marker='o', color='w', lw=0,
                           markerfacecolor='#f9e2af', markersize=6, label='Outliers'),
                ]
                ax.legend(handles=handles, facecolor='#313244',
                          edgecolor='#45475a', labelcolor='#cdd6f4', fontsize=8,
                          title="Box Plot Elements", title_fontsize=8)
                ax.set_ylabel(col)
                stats_txt = (f"Min {data.min():.2f}  │  Median {data.median():.2f}"
                             f"  │  Mean {data.mean():.2f}  │  Max {data.max():.2f}")
                ax.set_title(stats_txt, color='#a6adc8', fontsize=8, pad=4)

            # ── Line ────────────────────────────────
            elif kind == 'Line':
                y = data.reset_index(drop=True).values
                ax.plot(y, color='#89b4fa', linewidth=2, label=col, zorder=3)
                ax.fill_between(range(len(y)), y, alpha=0.18, color='#89b4fa')
                min_i, max_i = int(np.argmin(y)), int(np.argmax(y))
                ax.scatter([min_i], [y[min_i]], color='#f38ba8', zorder=5,
                           s=60, label=f'Min ({y[min_i]:.2f})')
                ax.scatter([max_i], [y[max_i]], color='#a6e3a1', zorder=5,
                           s=60, label=f'Max ({y[max_i]:.2f})')
                ax.legend(facecolor='#313244', edgecolor='#45475a',
                          labelcolor='#cdd6f4', fontsize=8,
                          title="Series", title_fontsize=8)
                ax.set_xlabel("Index"); ax.set_ylabel(col)

            # ── shared title ────────────────────────
            ax.set_title(f"{kind}  —  {col}", color='#cdd6f4',
                         fontsize=11, fontweight='bold', pad=10)
            fig.tight_layout()

        except Exception as e:
            messagebox.showerror("Plot Error", str(e))
            return

        canvas = FigureCanvasTkAgg(fig, master=self.chart_frame)
        canvas.draw()
        canvas.get_tk_widget().pack(fill=tk.BOTH, expand=True)
        plt.close(fig)
        self._add_history("📊 Chart Plotted", f"{kind} — column: {col}")

    # ── History ──────────────────────────────────

    def show_history_panel(self):
        self._clear_content()
        self._section_header("🕘 Activity History")

        if not self.history:
            tk.Label(self.content, text="No activity yet.\nLoad a file and start working!",
                     bg="#1e1e2e", fg="#6c7086", font=("Segoe UI", 10), justify=tk.CENTER).pack(expand=True)
            return

        # toolbar row
        bar = tk.Frame(self.content, bg="#1e1e2e")
        bar.pack(fill=tk.X, padx=14, pady=(0, 4))
        self._flat_btn(bar, "🗑  Clear History", self._clear_history,
                       bg="#f38ba8", fg="#1e1e2e").pack(side=tk.LEFT)
        self._flat_btn(bar, "📤  Export as CSV", lambda: self._export_history('csv'),
                       bg="#89b4fa", fg="#1e1e2e").pack(side=tk.LEFT, padx=6)
        self._flat_btn(bar, "📝  Export as TXT", lambda: self._export_history('txt'),
                       bg="#a6e3a1", fg="#1e1e2e").pack(side=tk.LEFT)
        tk.Label(bar, text=f"{len(self.history)} event(s) recorded",
                 bg="#1e1e2e", fg="#6c7086",
                 font=("Segoe UI", 8)).pack(side=tk.RIGHT, padx=4)

        self._sep()

        # treeview
        frame = tk.Frame(self.content, bg="#1e1e2e")
        frame.pack(fill=tk.BOTH, expand=True, padx=12, pady=(0, 10))

        style = ttk.Style()
        style.configure("Hist.Treeview", background="#181825", foreground="#cdd6f4",
                        fieldbackground="#181825", rowheight=26)
        style.configure("Hist.Treeview.Heading",
                        background="#313244", foreground="#cba6f7")

        cols = ("Time", "Event", "Detail")
        tree = ttk.Treeview(frame, columns=cols, show='headings',
                            style="Hist.Treeview", height=22)
        tree.heading("Time",   text="🕒  Timestamp")
        tree.heading("Event",  text="📌  Event")
        tree.heading("Detail", text="ℹ️  Detail")
        tree.column("Time",   width=175, anchor='w')
        tree.column("Event",  width=210, anchor='w')
        tree.column("Detail", width=420, anchor='w')

        tree.tag_configure('odd',  background='#1e1e2e')
        tree.tag_configure('even', background='#181825')

        for i, entry in enumerate(reversed(self.history)):
            tag = 'odd' if i % 2 == 0 else 'even'
            tree.insert('', tk.END,
                        values=(entry["time"], entry["event"], entry["detail"]),
                        tags=(tag,))

        vsb = ttk.Scrollbar(frame, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=vsb.set)
        vsb.pack(side=tk.RIGHT, fill=tk.Y)
        tree.pack(fill=tk.BOTH, expand=True)

    def _clear_history(self):
        if messagebox.askyesno("Clear History", "Remove all history entries?"):
            self.history.clear()
            self.show_history_panel()

    def _export_history(self, fmt='csv'):
        if not self.history:
            messagebox.showinfo("Empty", "No history to export."); return

        if fmt == 'csv':
            path = filedialog.asksaveasfilename(
                defaultextension=".csv",
                initialfile=f"history_{datetime.now().strftime('%Y%m%d_%H%M%S')}.csv",
                filetypes=[("CSV", "*.csv")])
            if not path:
                return
            try:
                df_hist = pd.DataFrame(self.history).rename(
                    columns={"time": "Timestamp", "event": "Event", "detail": "Detail"})
                df_hist.to_csv(path, index=False)
                self._add_history("📤 History Exported", f"CSV → {os.path.basename(path)}")
                messagebox.showinfo("Exported", f"History saved to:\n{path}")
            except Exception as e:
                messagebox.showerror("Export Error", str(e))

        elif fmt == 'txt':
            path = filedialog.asksaveasfilename(
                defaultextension=".txt",
                initialfile=f"history_{datetime.now().strftime('%Y%m%d_%H%M%S')}.txt",
                filetypes=[("Text", "*.txt")])
            if not path:
                return
            try:
                with open(path, 'w', encoding='utf-8') as f:
                    f.write("=" * 60 + "\n")
                    f.write("  ACTIVITY HISTORY — Excel Data Cleaning & Analysis Tool\n")
                    f.write(f"  Exported on: {self._ts()}\n")
                    f.write(f"  Total events: {len(self.history)}\n")
                    f.write("=" * 60 + "\n\n")
                    for i, entry in enumerate(self.history, 1):
                        f.write(f"[{i:>3}]  {entry['time']}\n")
                        f.write(f"       Event  : {entry['event']}\n")
                        f.write(f"       Detail : {entry['detail']}\n")
                        f.write("       " + "-" * 50 + "\n")
                self._add_history("📤 History Exported", f"TXT → {os.path.basename(path)}")
                messagebox.showinfo("Exported", f"History saved to:\n{path}")
            except Exception as e:
                messagebox.showerror("Export Error", str(e))


# ─────────────────────────────────────────────
#  Entry point
# ─────────────────────────────────────────────

if __name__ == "__main__":
    app = App()
    app.mainloop()