"""
ExperimentComparisonInterface.py

SQL-primary version with expandable experiment/cycle tree.

Core rules:
- Comparison.sqlite is the main database.
- Comparison.xlsx is only an exported mirror/report.
- Add / remove / rename / merge changes SQL first, then regenerates Excel.
- Experiment rows are expandable. Child rows are individual cycles.
- Selecting parent experiment rows plots normal overall/individual comparison.
- Selecting child cycle rows compares only those selected cycles.

Install:
    pip install numpy pandas matplotlib openpyxl xlrd

Run:
    python ExperimentComparisonInterface.py
"""

from __future__ import annotations

import math
import os
import re
import sqlite3
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Any, Optional

import numpy as np
import pandas as pd

import tkinter as tk
from tkinter import filedialog, messagebox, simpledialog, ttk

from matplotlib.figure import Figure
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg, NavigationToolbar2Tk

try:
    from openpyxl import load_workbook
except Exception:
    load_workbook = None


# =============================================================================
# Data structures
# =============================================================================


@dataclass
class TableRow:
    type: str
    name: str
    status: str
    sheet_name: str = ""
    raw_file: str = ""
    exp_num: str = ""
    contamination: str = ""


@dataclass
class Scale:
    x: Optional[tuple[float, float]] = None
    y: Optional[tuple[float, float]] = None
    v: Optional[tuple[float, float]] = None


# =============================================================================
# Dialogs
# =============================================================================


class ExperimentInfoDialog(simpledialog.Dialog):
    def __init__(self, parent: tk.Misc, default_exp_number: str = ""):
        self.default_exp_number = default_exp_number
        self.exp_number = ""
        self.dimension_name = ""
        self.contamination_status = ""
        super().__init__(parent, title="Experiment Information")

    def body(self, master: tk.Misc) -> tk.Widget:
        master.columnconfigure(0, weight=1)
        master.columnconfigure(1, weight=0)

        ttk.Label(master, text="Experiment number:", font=("TkDefaultFont", 10, "bold")).grid(row=0, column=0, sticky="w", padx=8, pady=(8, 2))
        self.exp_var = tk.StringVar(value=self.default_exp_number)
        exp_entry = ttk.Entry(master, textvariable=self.exp_var, width=48)
        exp_entry.grid(row=1, column=0, sticky="ew", padx=8, pady=(0, 8))

        ttk.Label(master, text="Dimension/name:", font=("TkDefaultFont", 10, "bold")).grid(row=2, column=0, sticky="w", padx=8, pady=(8, 2))
        self.name_var = tk.StringVar(value="")
        ttk.Entry(master, textvariable=self.name_var, width=48).grid(row=3, column=0, sticky="ew", padx=8, pady=(0, 8))

        contam_frame = ttk.LabelFrame(master, text="Contamination")
        contam_frame.grid(row=0, column=1, rowspan=4, sticky="nsew", padx=8, pady=8)
        self.contam_var = tk.StringVar(value="")
        ttk.Radiobutton(contam_frame, text="Contaminated", value="Contaminated", variable=self.contam_var).pack(anchor="w", padx=12, pady=(12, 6))
        ttk.Radiobutton(contam_frame, text="Non-contaminated", value="Non-contaminated", variable=self.contam_var).pack(anchor="w", padx=12, pady=6)
        return exp_entry

    def validate(self) -> bool:
        exp = self.exp_var.get().strip()
        name = self.name_var.get().strip()
        contam = self.contam_var.get().strip()
        if not exp:
            messagebox.showwarning("Missing input", "Experiment number cannot be empty.", parent=self)
            return False
        if not re.fullmatch(r"\d+", exp):
            messagebox.showwarning("Invalid experiment number", "Experiment number must contain digits only.", parent=self)
            return False
        if not name:
            messagebox.showwarning("Missing input", "Dimension/name cannot be empty.", parent=self)
            return False
        if not contam:
            messagebox.showwarning("Missing contamination selection", "Select either Contaminated or Non-contaminated.", parent=self)
            return False
        return True

    def apply(self) -> None:
        self.exp_number = self.exp_var.get().strip()
        self.dimension_name = self.name_var.get().strip()
        self.contamination_status = normalize_contamination_status(self.contam_var.get())


class ScaleDialog(simpledialog.Dialog):
    def __init__(self, parent: tk.Misc, scale: Scale):
        self.scale = scale
        self.result_scale: Optional[Scale] = None
        super().__init__(parent, title="Set Scale / Voltage [V] Filter")

    def body(self, master: tk.Misc) -> tk.Widget:
        labels = [
            "X min: Temperature (blank = auto)",
            "X max: Temperature (blank = auto)",
            "Y min: Heat flux (blank = auto)",
            "Y max: Heat flux (blank = auto)",
            "Voltage [V] / ID min (blank = all)",
            "Voltage [V] / ID max (blank = all)",
        ]
        defaults = ["", "", "", "", "", ""]
        if self.scale.x is not None:
            defaults[0], defaults[1] = map(str, self.scale.x)
        if self.scale.y is not None:
            defaults[2], defaults[3] = map(str, self.scale.y)
        if self.scale.v is not None:
            defaults[4], defaults[5] = map(str, self.scale.v)

        self.vars: list[tk.StringVar] = []
        for r, (label, default) in enumerate(zip(labels, defaults)):
            ttk.Label(master, text=label).grid(row=r, column=0, sticky="w", padx=8, pady=4)
            var = tk.StringVar(value=default)
            self.vars.append(var)
            ttk.Entry(master, textvariable=var, width=26).grid(row=r, column=1, sticky="ew", padx=8, pady=4)
        return master

    def validate(self) -> bool:
        try:
            x_range, x_blank = parse_range(self.vars[0].get(), self.vars[1].get(), "X / Temperature")
            y_range, y_blank = parse_range(self.vars[2].get(), self.vars[3].get(), "Y / Heat flux")
            v_range, v_blank = parse_range(self.vars[4].get(), self.vars[5].get(), "Voltage [V] / ID")
        except ValueError as exc:
            messagebox.showwarning("Scale input error", str(exc), parent=self)
            return False

        self.result_scale = Scale(
            x=None if x_blank else x_range,
            y=None if y_blank else y_range,
            v=None if v_blank else v_range,
        )
        return True


# =============================================================================
# Main app
# =============================================================================


class ExperimentComparisonInterface(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title("Experiment Comparison Interface - SQL PRIMARY + CYCLE TREE")
        self.geometry("1500x840")
        self.minsize(1180, 700)

        self.comparison_file = default_comparison_file()
        self.sqlite_file = get_sqlite_file_from_excel(self.comparison_file) if self.comparison_file else ""

        self.sort_param_count = 4
        self.filter_names = ["P1", "P2", "P3", "P4"]
        self.filter_values = [["All"] for _ in range(self.sort_param_count)]
        self.contam_filter_values = ["All"]

        self.table_rows: list[TableRow] = []
        self.all_table_rows: list[TableRow] = []
        self.selected_rows: list[int] = []
        self.selected_cycles: list[dict[str, str]] = []

        self.current_mode = "HighLow"
        self.view_mode = "Overall"
        self.scale = Scale()

        self._filter_listboxes: list[tk.Listbox] = []
        self._filter_name_vars: list[tk.StringVar] = []
        self._ignore_filter_events = False

        if self.comparison_file:
            self.ensure_sql_ready(rebuild_from_excel_if_empty=True)
            self.load_or_ask_sort_parameter_config()
        self.create_ui()
        if self.comparison_file:
            self.ensure_sql_ready(rebuild_from_excel_if_empty=True)
        self.refresh_experiment_list()
        self.update_view_mode_button_styles()
        self.update_high_low_button_styles()
        self.update_comparison_plot()

    # ------------------------------------------------------------------
    # UI
    # ------------------------------------------------------------------

    def create_ui(self) -> None:
        self.columnconfigure(0, weight=0)
        self.columnconfigure(1, weight=1)
        self.columnconfigure(2, weight=0)
        self.rowconfigure(0, weight=1)

        left = ttk.LabelFrame(self, text="Experiments and Comparison.xlsx")
        left.grid(row=0, column=0, sticky="nsew", padx=(10, 5), pady=10)
        left.configure(width=500)
        left.grid_propagate(False)
        left.columnconfigure(0, weight=1)
        left.rowconfigure(3, weight=1)

        self.file_label_var = tk.StringVar(value="")
        ttk.Label(left, textvariable=self.file_label_var, font=("TkDefaultFont", 9)).grid(row=0, column=0, sticky="ew", padx=8, pady=(8, 3))
        ttk.Button(left, text="Open / Select Comparison.xlsx", command=self.on_open_comparison).grid(row=1, column=0, sticky="ew", padx=8, pady=4)

        filter_frame = ttk.LabelFrame(left, text="Filter by name parameters")
        filter_frame.grid(row=2, column=0, sticky="nsew", padx=8, pady=4)
        total_filter_cols = self.sort_param_count + 2
        for c in range(total_filter_cols):
            filter_frame.columnconfigure(c, weight=1 if c < total_filter_cols - 1 else 0)

        for f in range(self.sort_param_count):
            var = tk.StringVar(value=self.filter_names[f])
            self._filter_name_vars.append(var)
            entry = ttk.Entry(filter_frame, textvariable=var, justify="center", width=8)
            entry.grid(row=0, column=f, sticky="ew", padx=2, pady=(4, 2))
            entry.bind("<FocusOut>", lambda _e: self.on_filter_name_changed())
            entry.bind("<Return>", lambda _e: self.on_filter_name_changed())
            lb = tk.Listbox(filter_frame, selectmode="extended", height=4, exportselection=False, font=("TkDefaultFont", 9))
            lb.grid(row=1, column=f, sticky="nsew", padx=2, pady=(0, 4))
            lb.bind("<<ListboxSelect>>", lambda _e: self.on_filter_changed())
            self._filter_listboxes.append(lb)

        contam_col = self.sort_param_count
        reset_col = self.sort_param_count + 1
        ttk.Label(filter_frame, text="Contamination", font=("TkDefaultFont", 9, "bold")).grid(row=0, column=contam_col, sticky="ew", padx=2, pady=(4, 2))
        self.contam_listbox = tk.Listbox(filter_frame, selectmode="extended", height=4, exportselection=False, font=("TkDefaultFont", 9))
        self.contam_listbox.grid(row=1, column=contam_col, sticky="nsew", padx=2, pady=(0, 4))
        self.contam_listbox.bind("<<ListboxSelect>>", lambda _e: self.on_filter_changed())
        ttk.Button(
            filter_frame,
            text="Change Params",
            command=self.on_change_sort_parameter_config,
        ).grid(
            row=0,
            column=reset_col,
            sticky="nsew",
            padx=4,
            pady=(4, 2),
        )
        ttk.Button(filter_frame, text="Reset", command=self.on_reset_filters).grid(
            row=1, column=reset_col, sticky="nsew", padx=4, pady=(0, 4)
        )

        # Treeview uses #0 column for hierarchy/arrow and experiment/cycle name.
        self.exp_tree = ttk.Treeview(left, columns=("Type", "Status"), show="tree headings", selectmode="extended")
        self.exp_tree.heading("#0", text="Name")
        self.exp_tree.heading("Type", text="Type")
        self.exp_tree.heading("Status", text="Status")
        self.exp_tree.column("#0", width=285, minwidth=180, stretch=True)
        self.exp_tree.column("Type", width=120, minwidth=80, stretch=False)
        self.exp_tree.column("Status", width=90, minwidth=70, stretch=False)
        self.exp_tree.grid(row=3, column=0, sticky="nsew", padx=8, pady=4)
        self.exp_tree.bind("<<TreeviewSelect>>", self.on_table_selection)
        self.exp_tree.bind("<<TreeviewOpen>>", self.on_tree_open)
        self.exp_tree.bind("<<TreeviewClose>>", self.on_tree_close)
        self.exp_tree.tag_configure("noncont", background="#DBFFDB")
        self.exp_tree.tag_configure("cont", background="#FFD1E0")
        self.exp_tree.tag_configure("raw", background="#FFE6D1")
        self.exp_tree.tag_configure("cycle", background="#F7F7F7")

        buttons = [
            ("Use All Visible Added Sheets", self.on_use_all_added),
            ("+ Add New Experiment", self.on_add_experiment),
            ("Merge Selected Experiments", self.on_merge_selected_experiments),
            ("Remove Existing Experiment", self.on_remove_experiment),
            ("Change Experiment Name", self.on_change_experiment_name),
            ("Refresh List", self.refresh_and_plot),
            ("Save Current Plot", self.on_save_current_comparison),
            ("Rebuild SQL from Excel", self.on_rebuild_sql_from_excel),
            ("Export Excel from SQL", self.on_export_excel_from_sql),
        ]
        for i, (txt, cmd) in enumerate(buttons, start=4):
            ttk.Button(left, text=txt, command=cmd).grid(row=i, column=0, sticky="ew", padx=8, pady=3)

        self.status_label_var = tk.StringVar(value="Ready")
        ttk.Label(left, textvariable=self.status_label_var, font=("TkDefaultFont", 9, "italic")).grid(row=13, column=0, sticky="ew", padx=8, pady=(3, 8))

        center = ttk.LabelFrame(self, text="Graph")
        center.grid(row=0, column=1, sticky="nsew", padx=5, pady=10)
        center.columnconfigure(0, weight=1)
        center.rowconfigure(1, weight=1)
        self.mode_label_var = tk.StringVar(value="Overall Comparison | Mode: High to Low")
        ttk.Label(center, textvariable=self.mode_label_var, font=("TkDefaultFont", 12, "bold")).grid(row=0, column=0, sticky="ew", padx=8, pady=(8, 4))

        self.figure = Figure(figsize=(8.8, 6.2), dpi=100)
        self.ax = self.figure.add_subplot(111)
        self.ax.set_title("Comparison Graph")
        self.ax.set_xlabel("Temperature (°C)")
        self.ax.set_ylabel("Heat Flux (W/cm²)")
        self.ax.grid(True)

        canvas_frame = ttk.Frame(center)
        canvas_frame.grid(row=1, column=0, sticky="nsew", padx=8, pady=(0, 8))
        canvas_frame.rowconfigure(0, weight=1)
        canvas_frame.columnconfigure(0, weight=1)
        self.canvas = FigureCanvasTkAgg(self.figure, master=canvas_frame)
        self.canvas.get_tk_widget().grid(row=0, column=0, sticky="nsew")
        toolbar = NavigationToolbar2Tk(self.canvas, canvas_frame, pack_toolbar=False)
        toolbar.grid(row=1, column=0, sticky="ew")

        right = ttk.LabelFrame(self, text="Controls")
        right.grid(row=0, column=2, sticky="nsew", padx=(5, 10), pady=10)
        right.configure(width=260)
        right.grid_propagate(False)
        right.columnconfigure(0, weight=1)

        ttk.Button(right, text="Set Scale", command=self.on_set_scale).grid(row=0, column=0, sticky="ew", padx=10, pady=(10, 4))
        ttk.Button(right, text="Auto Scale", command=self.on_auto_scale).grid(row=1, column=0, sticky="ew", padx=10, pady=4)
        self.btn_highlow = ttk.Button(right, text="High to Low", command=lambda: self.set_mode_and_plot("HighLow"))
        self.btn_highlow.grid(row=3, column=0, sticky="ew", padx=10, pady=(18, 4))
        self.btn_lowhigh = ttk.Button(right, text="Low to High", command=lambda: self.set_mode_and_plot("LowHigh"))
        self.btn_lowhigh.grid(row=4, column=0, sticky="ew", padx=10, pady=4)
        self.btn_both = ttk.Button(right, text="H2L & L2H", command=lambda: self.set_mode_and_plot("Both"))
        self.btn_both.grid(row=5, column=0, sticky="ew", padx=10, pady=4)
        ttk.Button(right, text="Save Both High/Low Modes", command=self.on_save_both_modes).grid(row=6, column=0, sticky="ew", padx=10, pady=4)

        help_text = (
            "Tree behavior:\n"
            "• Parent experiment rows are expandable.\n"
            "• Expand > to show R1, R2, R3...\n"
            "• Select parent rows for normal comparison.\n"
            "• Select child cycle rows to compare cycles.\n\n"
            "SQL-primary workflow:\n"
            "• Add / remove / rename / merge writes SQL first.\n"
            "• Comparison.xlsx is regenerated from SQL.\n"
            "• Plotting reads SQL.\n\n"
            "Merge rule:\n"
            "• Select 2+ ADDED parent experiments.\n"
            "• P1, P2, P3, P4 must match.\n"
            "• H2L cycles become R1, R3, R5...\n"
            "• L2H cycles become R2, R4, R6..."
        )
        help_box = tk.Text(right, height=24, wrap="word", font=("TkDefaultFont", 9))
        help_box.insert("1.0", help_text)
        help_box.configure(state="disabled")
        help_box.grid(row=7, column=0, sticky="nsew", padx=10, pady=(10, 4))
        right.rowconfigure(7, weight=1)

        ttk.Label(right, text="Interface Mode", font=("TkDefaultFont", 10, "bold"), anchor="center").grid(row=8, column=0, sticky="ew", padx=10, pady=(8, 2))
        self.btn_individual = ttk.Button(right, text="Individual Comparison", command=lambda: self.set_view_mode_and_plot("Individual"))
        self.btn_individual.grid(row=9, column=0, sticky="ew", padx=10, pady=4)
        self.btn_overall = ttk.Button(right, text="Overall Comparison", command=lambda: self.set_view_mode_and_plot("Overall"))
        self.btn_overall.grid(row=10, column=0, sticky="ew", padx=10, pady=(4, 10))

    # ------------------------------------------------------------------
    # Core actions
    # ------------------------------------------------------------------

    def set_status(self, text: str) -> None:
        self.status_label_var.set(text)
        self.update_idletasks()

    def ensure_sql_ready(self, rebuild_from_excel_if_empty: bool = False) -> None:
        if not self.comparison_file:
            return
        self.sqlite_file = get_sqlite_file_from_excel(self.comparison_file)
        initialize_database(self.sqlite_file)
        if rebuild_from_excel_if_empty and not sqlite_has_experiments(self.sqlite_file) and os.path.isfile(self.comparison_file):
            rebuild_sql_from_excel(self.comparison_file, self.sqlite_file)

    def load_or_ask_sort_parameter_config(self) -> None:
        if not self.sqlite_file:
            return
        count, names = get_sort_parameter_config(self.sqlite_file)
        if count <= 0 or not names:
            count, names = ask_sort_parameter_config(self, default_count=4, default_names=["P1", "P2", "P3", "P4"])
            save_sort_parameter_config(self.sqlite_file, count, names)
            update_experiment_sort_params_in_sql(self.sqlite_file, count)
        self.sort_param_count = count
        self.filter_names = names[:count]
        self.filter_values = [["All"] for _ in range(count)]

    def on_change_sort_parameter_config(self) -> None:
        try:
            self.ensure_sql_ready(rebuild_from_excel_if_empty=True)
            count, names = ask_sort_parameter_config(
                self,
                default_count=self.sort_param_count,
                default_names=self.filter_names,
            )
            save_sort_parameter_config(self.sqlite_file, count, names)
            update_experiment_sort_params_in_sql(self.sqlite_file, count)

            self.sort_param_count = count
            self.filter_names = names[:count]
            self.filter_values = [["All"] for _ in range(count)]
            self.contam_filter_values = ["All"]
            self.selected_rows = []
            self.selected_cycles = []
            self._filter_listboxes = []
            self._filter_name_vars = []

            for child in self.winfo_children():
                child.destroy()

            self.create_ui()
            self.refresh_experiment_list()
            self.update_view_mode_button_styles()
            self.update_high_low_button_styles()
            self.update_comparison_plot()
            self.set_status("Sorting parameter count/names saved to SQL.")
        except Exception as exc:
            messagebox.showerror("Sorting parameter config failed", str(exc), parent=self)

    def sync_excel_from_sql(self) -> None:
        self.ensure_sql_ready()
        export_excel_from_sql(self.sqlite_file, self.comparison_file)

    def on_open_comparison(self) -> None:
        file_path = filedialog.askopenfilename(
            title="Select Comparison.xlsx file",
            filetypes=[("Excel Files", "*.xlsx *.xls"), ("All files", "*.*")],
        )
        if not file_path:
            return
        self.comparison_file = file_path
        self.sqlite_file = get_sqlite_file_from_excel(self.comparison_file)
        initialize_database(self.sqlite_file)
        self.load_or_ask_sort_parameter_config()
        if not sqlite_has_experiments(self.sqlite_file):
            rebuild_sql_from_excel(self.comparison_file, self.sqlite_file)
        self.selected_rows = []
        self.selected_cycles = []
        self.refresh_and_plot()
        messagebox.showinfo("SQL ready", f"Main database:\n{self.sqlite_file}\n\nExcel mirror:\n{self.comparison_file}", parent=self)

    def on_add_experiment(self) -> None:
        try:
            raw_file = self.pick_raw_file_for_add()
            if not raw_file:
                return
            base_name = Path(raw_file).stem
            m = re.search(r"T(\d+)", base_name)
            default_exp_number = m.group(1) if m else ""
            dlg = ExperimentInfoDialog(self, default_exp_number)
            if not dlg.exp_number or not dlg.dimension_name or not dlg.contamination_status:
                return
            if not self.comparison_file:
                raw_path = str(Path(raw_file).parent)
                comparison_folder = os.path.join(raw_path, "Comparison")
                os.makedirs(comparison_folder, exist_ok=True)
                self.comparison_file = os.path.join(comparison_folder, "Comparison.xlsx")
            self.ensure_sql_ready()
            self.set_status("Adding experiment to SQL...")
            info = process_raw_experiment_to_sql(raw_file, dlg.exp_number, dlg.dimension_name, dlg.contamination_status, self.sqlite_file)
            self.set_status("Regenerating Excel from SQL...")
            self.sync_excel_from_sql()
            self.refresh_experiment_list()
            self.selected_rows = [i for i, r in enumerate(self.table_rows) if r.sheet_name == info["summary_sheet"]]
            self.selected_cycles = []
            self._apply_tree_selection_from_selected_rows()
            self.update_comparison_plot()
            messagebox.showinfo("Done", f"Experiment added to SQL and Excel was regenerated.\n\n{info['summary_sheet']}\n{info['cycle_sheet']}", parent=self)
        except Exception as exc:
            self.set_status("Add experiment failed.")
            messagebox.showerror("Add failed", str(exc), parent=self)

    def pick_raw_file_for_add(self) -> str:
        selected_raw = [r for r in self.selected_rows if 0 <= r < len(self.table_rows) and self.table_rows[r].status.lower() == "not added"]
        if len(selected_raw) == 1:
            return self.table_rows[selected_raw[0]].raw_file
        start_folder = get_raw_folder_from_comparison(self.comparison_file)
        if not os.path.isdir(start_folder):
            start_folder = os.getcwd()
        return filedialog.askopenfilename(
            title="Select raw experiment Excel file",
            initialdir=start_folder,
            filetypes=[("Excel Files", "*.xlsx *.xls"), ("All files", "*.*")],
        )

    def on_merge_selected_experiments(self) -> None:
        try:
            if not self.comparison_file:
                messagebox.showwarning("Merge", "Select or create Comparison.xlsx first.", parent=self)
                return
            self.ensure_sql_ready(rebuild_from_excel_if_empty=True)
            selected_sheets = self.get_explicit_selected_summary_sheets()
            if len(selected_sheets) < 2:
                messagebox.showinfo("Merge", "Select two or more ADDED parent experiments first. Do not select cycle rows for merge.", parent=self)
                return
            meta = get_experiments_meta_from_sql(self.sqlite_file, selected_sheets)
            if len(meta) != len(selected_sheets):
                raise RuntimeError("Some selected experiments were not found in SQL.")
            params = {tuple(str(m.get(f"p{i}", "")) for i in range(1, self.sort_param_count + 1)) for m in meta}
            if len(params) != 1:
                detail = "\n".join(f"{m['summary_sheet']}: {m['p1']}_{m['p2']}_{m['p3']}_{m['p4']}" for m in meta)
                messagebox.showwarning("Merge not allowed", "Selected experiments must have the same sorting parameter values.\n\n" + detail, parent=self)
                return
            param_values = list(next(iter(params)))
            test_labels = [normalize_test_label(m["experiment"] or m["summary_sheet"]) for m in meta]
            merged_test = "&".join(test_labels)
            merged_middle = f"{merged_test}_" + "_".join(param_values)
            merged_summary = make_sheet_name("T", merged_middle, "")
            merged_cycle = make_sheet_name("C", merged_middle, "")
            if sqlite_experiment_exists(self.sqlite_file, merged_summary):
                if not messagebox.askyesno("Replace merged experiment?", f"{merged_summary} already exists. Replace it?", parent=self, icon="warning"):
                    return
            self.set_status("Merging in SQL...")
            merge_experiments_in_sql(self.sqlite_file, selected_sheets, merged_summary, merged_cycle)
            self.set_status("Regenerating Excel from SQL...")
            self.sync_excel_from_sql()
            self.selected_rows = []
            self.selected_cycles = []
            self.refresh_and_plot()
            messagebox.showinfo("Merge complete", f"Created merged experiment:\n\n{merged_summary}", parent=self)
        except Exception as exc:
            self.set_status("Merge failed.")
            messagebox.showerror("Merge failed", str(exc), parent=self)

    def on_remove_experiment(self) -> None:
        try:
            self.ensure_sql_ready(rebuild_from_excel_if_empty=True)
            selected_sheets = self.get_explicit_selected_summary_sheets()
            if not selected_sheets:
                messagebox.showinfo("Remove", "Select one or more ADDED parent experiment rows first.", parent=self)
                return
            display_list = "\n".join(f"• {s}" for s in selected_sheets)
            if not messagebox.askyesno("Confirm remove", "Remove from SQL database? Excel will be regenerated.\n\n" + display_list, parent=self, icon="warning"):
                return
            remove_experiments_from_sql(self.sqlite_file, selected_sheets)
            self.sync_excel_from_sql()
            self.selected_rows = []
            self.selected_cycles = []
            self.refresh_and_plot()
            self.set_status("Removed from SQL and Excel regenerated.")
        except Exception as exc:
            messagebox.showerror("Remove failed", str(exc), parent=self)

    def on_change_experiment_name(self) -> None:
        try:
            self.ensure_sql_ready(rebuild_from_excel_if_empty=True)
            selected = self.get_explicit_selected_summary_sheets()
            if len(selected) != 1:
                messagebox.showinfo("Rename", "Select exactly one ADDED parent experiment row first.", parent=self)
                return
            old_summary = selected[0]
            exp_num = parse_experiment_number(old_summary)
            if not exp_num:
                raise RuntimeError("Could not detect experiment number.")
            default_name = get_dimension_part_from_summary_sheet(old_summary)
            new_dim = simpledialog.askstring(f"Rename {old_summary}", "New dimension/name:", initialvalue=default_name, parent=self)
            if new_dim is None:
                return
            new_dim = new_dim.strip()
            if not new_dim:
                raise RuntimeError("New dimension/name cannot be empty.")
            rename_experiment_in_sql(self.sqlite_file, old_summary, exp_num, new_dim)
            self.sync_excel_from_sql()
            self.selected_rows = []
            self.selected_cycles = []
            self.refresh_and_plot()
            self.set_status("Renamed in SQL and Excel regenerated.")
        except Exception as exc:
            messagebox.showerror("Rename failed", str(exc), parent=self)

    def on_rebuild_sql_from_excel(self) -> None:
        try:
            if not self.comparison_file or not os.path.isfile(self.comparison_file):
                messagebox.showwarning("SQL", "No Comparison.xlsx file selected.", parent=self)
                return
            self.sqlite_file = get_sqlite_file_from_excel(self.comparison_file)
            rebuild_sql_from_excel(self.comparison_file, self.sqlite_file)
            self.selected_rows = []
            self.selected_cycles = []
            self.refresh_and_plot()
            messagebox.showinfo("SQL rebuilt", f"SQL rebuilt from Excel:\n\n{self.sqlite_file}", parent=self)
        except Exception as exc:
            messagebox.showerror("SQL rebuild failed", str(exc), parent=self)

    def on_export_excel_from_sql(self) -> None:
        try:
            self.ensure_sql_ready()
            self.sync_excel_from_sql()
            self.refresh_and_plot()
            messagebox.showinfo("Excel exported", f"Excel regenerated from SQL:\n\n{self.comparison_file}", parent=self)
        except Exception as exc:
            messagebox.showerror("Excel export failed", str(exc), parent=self)

    # ------------------------------------------------------------------
    # Tree selection and filters
    # ------------------------------------------------------------------

    def on_tree_open(self, _event: tk.Event) -> None:
        # Tkinter automatically changes the arrow from > to v.
        pass

    def on_tree_close(self, _event: tk.Event) -> None:
        # Tkinter automatically changes the arrow from v to >.
        pass

    def on_table_selection(self, _event: Optional[tk.Event] = None) -> None:
        selected_items = list(self.exp_tree.selection())
        if not selected_items:
            self.selected_rows = []
            self.selected_cycles = []
            self.update_comparison_plot()
            return

        selected_experiments: list[str] = []
        selected_cycles: list[dict[str, str]] = []
        selected_raw_indices: list[int] = []

        for iid in selected_items:
            if iid.startswith("exp::"):
                summary_sheet = iid.split("::", 1)[1]
                # If parent row is selected while open, collapse it and use parent selection.
                if self.exp_tree.item(iid, "open"):
                    self.exp_tree.item(iid, open=False)
                selected_experiments.append(summary_sheet)
            elif iid.startswith("cycle::"):
                _prefix, summary_sheet, cycle_num = iid.split("::", 2)
                selected_cycles.append({"summary_sheet": summary_sheet, "cycle": cycle_num})
            elif iid.startswith("raw::"):
                try:
                    selected_raw_indices.append(int(iid.split("::", 1)[1]))
                except Exception:
                    pass

        if selected_cycles:
            self.selected_cycles = selected_cycles
            self.selected_rows = []
            self.view_mode = "CycleCompare"
            self.update_view_mode_button_styles()
            self.update_comparison_plot()
            return

        self.selected_cycles = []
        if selected_experiments:
            self.selected_rows = [i for i, row in enumerate(self.table_rows) if row.sheet_name in selected_experiments]
            if self.view_mode == "CycleCompare":
                self.view_mode = "Overall"
                self.update_view_mode_button_styles()
            self.update_comparison_plot()
            return

        if selected_raw_indices:
            self.selected_rows = selected_raw_indices
            self.ax.clear()
            self.ax.set_title("Selected raw experiment is not added yet")
            self.ax.set_xlabel("Temperature (°C)")
            self.ax.set_ylabel("Heat Flux (W/cm²)")
            self.ax.grid(True)
            self.canvas.draw_idle()
            self.set_status("Selected raw file. Click + Add New Experiment.")
            return

        self.update_comparison_plot()

    def on_use_all_added(self) -> None:
        if self.view_mode.lower() == "individual":
            messagebox.showinfo("Individual Comparison", "Individual mode uses one experiment at a time.", parent=self)
            return
        self.selected_rows = []
        self.selected_cycles = []
        self.exp_tree.selection_remove(self.exp_tree.selection())
        if self.view_mode == "CycleCompare":
            self.view_mode = "Overall"
            self.update_view_mode_button_styles()
        self.update_comparison_plot()

    def refresh_and_plot(self) -> None:
        self.refresh_experiment_list()
        self.update_comparison_plot()

    def refresh_experiment_list(self) -> None:
        self.all_table_rows = []
        self.table_rows = []
        comparison_exists = bool(self.comparison_file)
        added_exp_nums: list[str] = []
        if comparison_exists:
            self.ensure_sql_ready(rebuild_from_excel_if_empty=True)
            rows = read_table_rows_from_sql(self.sqlite_file)
            self.all_table_rows.extend(rows)
            added_exp_nums = unique_stable([r.exp_num for r in rows if r.exp_num])
        raw_folder = get_raw_folder_from_comparison(self.comparison_file)
        for raw_file in list_raw_excel_files(raw_folder):
            exp_num = parse_experiment_number(Path(raw_file).stem)
            if exp_num and exp_num not in added_exp_nums:
                self.all_table_rows.append(TableRow("Raw Excel file", Path(raw_file).name, "NOT ADDED", raw_file=raw_file, exp_num=exp_num))
        self.update_filter_dropdown_options()
        self.apply_filters_and_refresh_table(clear_selection=False)
        if comparison_exists:
            self.file_label_var.set(f"SQL main: {shorten_path(self.sqlite_file, 34)} | Excel mirror: {shorten_path(self.comparison_file, 34)}")
        else:
            self.file_label_var.set("No Comparison.xlsx selected/found")
        self.set_status(f"{self.count_status_in_all('ADDED')} added, {self.count_status_in_all('NOT ADDED')} not added. Visible: {len(self.table_rows)} / {len(self.all_table_rows)}.")

    def count_status_in_all(self, status_text: str) -> int:
        return sum(1 for r in self.all_table_rows if r.status.lower() == status_text.lower())

    def on_filter_name_changed(self) -> None:
        for f, var in enumerate(self._filter_name_vars):
            name = var.get().strip() or f"P{f + 1}"
            var.set(name)
            self.filter_names[f] = name
        if self.sqlite_file:
            try:
                save_sort_parameter_config(self.sqlite_file, self.sort_param_count, self.filter_names)
                self.set_status("Sorting parameter names saved to SQL.")
            except Exception as exc:
                self.set_status(f"Could not save sorting parameter names: {exc}")

    def on_filter_changed(self) -> None:
        if self._ignore_filter_events:
            return
        for f, lb in enumerate(self._filter_listboxes):
            vals = normalize_filter_selection([lb.get(i) for i in lb.curselection()])
            self.filter_values[f] = vals
            self._set_listbox_selection(lb, vals)
        vals = normalize_filter_selection([self.contam_listbox.get(i) for i in self.contam_listbox.curselection()])
        self.contam_filter_values = vals
        self._set_listbox_selection(self.contam_listbox, vals)
        self.selected_rows = []
        self.selected_cycles = []
        self.apply_filters_and_refresh_table(clear_selection=True)
        self.update_comparison_plot()

    def on_reset_filters(self) -> None:
        self.filter_values = [["All"] for _ in range(self.sort_param_count)]
        self.contam_filter_values = ["All"]
        self.selected_rows = []
        self.selected_cycles = []
        self.update_filter_dropdown_options()
        self.apply_filters_and_refresh_table(clear_selection=True)
        self.update_comparison_plot()

    def update_filter_dropdown_options(self) -> None:
        self._ignore_filter_events = True
        try:
            for f, lb in enumerate(self._filter_listboxes):
                vals = sort_filter_values([get_row_parameter_value(r, f + 1) for r in self.all_table_rows if r.status.lower() == "added"])
                items = ["All"] + vals
                selected = [v for v in normalize_filter_selection(self.filter_values[f]) if v in items] or ["All"]
                if "All" in selected and len(selected) > 1:
                    selected = [v for v in selected if v != "All"] or ["All"]
                lb.delete(0, tk.END)
                for item in items:
                    lb.insert(tk.END, item)
                self._set_listbox_selection(lb, selected)
                self.filter_values[f] = selected
            contam_items = ["All", "Contaminated", "Non-contaminated"]
            selected = [v for v in normalize_filter_selection(self.contam_filter_values) if v in contam_items] or ["All"]
            if "All" in selected and len(selected) > 1:
                selected = [v for v in selected if v != "All"] or ["All"]
            self.contam_listbox.delete(0, tk.END)
            for item in contam_items:
                self.contam_listbox.insert(tk.END, item)
            self._set_listbox_selection(self.contam_listbox, selected)
            self.contam_filter_values = selected
        finally:
            self._ignore_filter_events = False

    def _set_listbox_selection(self, lb: tk.Listbox, values: list[str]) -> None:
        lb.selection_clear(0, tk.END)
        value_set = set(values)
        for i in range(lb.size()):
            if lb.get(i) in value_set:
                lb.selection_set(i)

    def apply_filters_and_refresh_table(self, clear_selection: bool) -> None:
        if clear_selection:
            self.selected_rows = []
            self.selected_cycles = []
        self.table_rows = self.get_filtered_table_rows()
        for iid in self.exp_tree.get_children():
            self.exp_tree.delete(iid)
        for idx, row in enumerate(self.table_rows):
            if row.status.lower() == "added":
                parent_iid = f"exp::{row.sheet_name}"
                tag = "cont" if normalize_contamination_status(row.contamination) == "Contaminated" else "noncont"
                self.exp_tree.insert("", "end", iid=parent_iid, text=row.name, values=(row.type, row.status), tags=(tag,), open=False)
                for cyc in get_cycles_for_experiment_from_sql(self.sqlite_file, row.sheet_name):
                    cycle_num = str(cyc["cycle"])
                    cycle_label = str(cyc.get("cycle_label") or f"R{cycle_num}")
                    direction = str(cyc["direction"])
                    child_iid = f"cycle::{row.sheet_name}::{cycle_num}"
                    display = f"{row.sheet_name}_{cycle_label}"
                    self.exp_tree.insert(parent_iid, "end", iid=child_iid, text=display, values=("Cycle", direction), tags=("cycle",))
            else:
                raw_iid = f"raw::{idx}"
                self.exp_tree.insert("", "end", iid=raw_iid, text=row.name, values=(row.type, row.status), tags=("raw",))
        self._apply_tree_selection_from_selected_rows()

    def _apply_tree_selection_from_selected_rows(self) -> None:
        self.exp_tree.selection_remove(self.exp_tree.selection())
        for r in self.selected_rows:
            if 0 <= r < len(self.table_rows):
                row = self.table_rows[r]
                iid = f"exp::{row.sheet_name}" if row.status.lower() == "added" else f"raw::{r}"
                if self.exp_tree.exists(iid):
                    self.exp_tree.selection_add(iid)
                    self.exp_tree.see(iid)

    def get_filtered_table_rows(self) -> list[TableRow]:
        active = any(not is_all_filter(v) for v in self.filter_values) or not is_all_filter(self.contam_filter_values)
        out = []
        for row in self.all_table_rows:
            if row.status.lower() != "added":
                if not active:
                    out.append(row)
                continue
            ok = True
            for f in range(self.sort_param_count):
                selected = normalize_filter_selection(self.filter_values[f])
                if not is_all_filter(selected) and get_row_parameter_value(row, f + 1) not in selected:
                    ok = False
                    break
            if ok and not is_all_filter(self.contam_filter_values):
                ok = normalize_contamination_status(row.contamination) in normalize_filter_selection(self.contam_filter_values)
            if ok:
                out.append(row)
        return out

    def get_explicit_selected_summary_sheets(self) -> list[str]:
        out = []
        for r in self.selected_rows:
            if 0 <= r < len(self.table_rows):
                row = self.table_rows[r]
                if row.status.lower() == "added" and row.sheet_name:
                    out.append(row.sheet_name)
        return unique_stable(out)

    def get_selected_summary_sheets(self) -> list[str]:
        rows = self.selected_rows if self.selected_rows else list(range(len(self.table_rows)))
        out = []
        for r in rows:
            if 0 <= r < len(self.table_rows):
                row = self.table_rows[r]
                if row.status.lower() == "added" and row.sheet_name:
                    out.append(row.sheet_name)
        return unique_stable(out)

    def get_single_selected_summary_sheet(self) -> str:
        sheets = self.get_selected_summary_sheets()
        return sheets[-1] if sheets else ""

    # ------------------------------------------------------------------
    # Plot controls
    # ------------------------------------------------------------------

    def set_mode_and_plot(self, mode_name: str) -> None:
        self.current_mode = mode_name
        self.update_high_low_button_styles()
        self.update_comparison_plot()

    def set_view_mode_and_plot(self, view_mode_name: str) -> None:
        self.view_mode = view_mode_name
        self.selected_cycles = []
        if self.view_mode.lower() == "individual" and len(self.selected_rows) > 1:
            self.selected_rows = [self.selected_rows[-1]]
            self._apply_tree_selection_from_selected_rows()
        self.update_view_mode_button_styles()
        self.update_comparison_plot()

    def update_view_mode_button_styles(self) -> None:
        self.btn_individual.configure(text="✓ Individual Comparison" if self.view_mode.lower() == "individual" else "Individual Comparison")
        self.btn_overall.configure(text="✓ Overall Comparison" if self.view_mode.lower() == "overall" else "Overall Comparison")

    def update_high_low_button_styles(self) -> None:
        self.btn_highlow.configure(text="✓ High to Low" if self.current_mode.lower() == "highlow" else "High to Low")
        self.btn_lowhigh.configure(text="✓ Low to High" if self.current_mode.lower() == "lowhigh" else "Low to High")
        self.btn_both.configure(text="✓ H2L & L2H" if self.current_mode.lower() == "both" else "H2L & L2H")

    def on_set_scale(self) -> None:
        dlg = ScaleDialog(self, self.scale)
        if dlg.result_scale is not None:
            self.scale = dlg.result_scale
            self.update_comparison_plot()

    def on_auto_scale(self) -> None:
        self.scale = Scale()
        self.update_comparison_plot()

    def update_comparison_plot(self) -> None:
        self.ax.clear()
        mode_text = mode_name_to_text(self.current_mode)
        if self.view_mode == "CycleCompare":
            self.mode_label_var.set("Selected Cycle Comparison")
        else:
            self.mode_label_var.set(f"{self.view_mode} Comparison | Mode: {mode_text}")
        if not self.sqlite_file or not os.path.isfile(self.sqlite_file):
            self.ax.set_title("Select Comparison.xlsx to create/open SQL database")
            self.ax.set_xlabel("Temperature (°C)")
            self.ax.set_ylabel("Heat Flux (W/cm²)")
            self.ax.grid(True)
            self.canvas.draw_idle()
            return
        try:
            if self.view_mode == "CycleCompare" and self.selected_cycles:
                meta = plot_custom_cycles_from_sql(self.ax, self.sqlite_file, self.selected_cycles, self.scale)
                self.set_status(f"Selected cycle comparison: {len(self.selected_cycles)} cycle(s)." if meta["any_data_plotted"] else "Selected cycles: no valid data.")
            elif self.view_mode.lower() == "overall":
                sheets = self.get_selected_summary_sheets()
                if not sheets:
                    self.ax.set_title("No added comparison sheets selected")
                    self.ax.grid(True)
                    self.canvas.draw_idle()
                    return
                meta = plot_overall_from_sql(self.ax, self.sqlite_file, sheets, self.current_mode, self.scale)
                self.set_status(f"Overall: {len(sheets)} experiment(s), {mode_text}." if meta["any_data_plotted"] else "Overall: no valid data.")
            else:
                sheet = self.get_single_selected_summary_sheet()
                if not sheet:
                    self.ax.set_title("Select one experiment for Individual Comparison")
                    self.ax.grid(True)
                    self.canvas.draw_idle()
                    return
                meta = plot_individual_from_sql(self.ax, self.sqlite_file, sheet, self.current_mode, self.scale)
                self.set_status(f"Individual: {sheet}, {mode_text}." if meta["any_data_plotted"] else "Individual: no valid cycle data.")
        except Exception as exc:
            self.ax.clear()
            self.ax.set_title("Plot failed")
            self.ax.set_xlabel("Temperature (°C)")
            self.ax.set_ylabel("Heat Flux (W/cm²)")
            self.ax.grid(True)
            self.set_status(f"Plot failed: {exc}")
        self.figure.tight_layout()
        self.canvas.draw_idle()

    def on_save_current_comparison(self) -> None:
        try:
            path = self.save_current_plot(self.current_mode)
            if path:
                messagebox.showinfo("Saved", f"Saved plot:\n{path}", parent=self)
        except Exception as exc:
            messagebox.showerror("Save failed", str(exc), parent=self)

    def on_save_both_modes(self) -> None:
        old = self.current_mode
        try:
            self.current_mode = "HighLow"
            f1 = self.save_current_plot("HighLow")
            self.current_mode = "LowHigh"
            f2 = self.save_current_plot("LowHigh")
            self.current_mode = old
            messagebox.showinfo("Saved", f"Saved both modes:\n{f1}\n{f2}", parent=self)
        except Exception as exc:
            self.current_mode = old
            messagebox.showerror("Save failed", str(exc), parent=self)

    def save_current_plot(self, mode_name: str) -> str:
        if not self.comparison_file:
            raise RuntimeError("No Comparison.xlsx path is selected.")
        plot_folder = os.path.join(str(Path(self.comparison_file).parent), "Comparison_Plots")
        os.makedirs(plot_folder, exist_ok=True)
        mode_stem = {"highlow": "HighToLow", "lowhigh": "LowToHigh", "both": "H2L_and_L2H"}.get(mode_name.lower(), mode_name)
        if self.view_mode == "CycleCompare":
            suggested = f"Selected_Cycles_{mode_stem}.png"
        elif self.view_mode.lower() == "overall":
            suggested = f"Overall_Comparison_{mode_stem}.png"
        else:
            sheet = self.get_single_selected_summary_sheet() or "Experiment"
            suggested = f"Individual_{make_safe_file_name(sheet)}_{mode_stem}.png"
        path = filedialog.asksaveasfilename(title="Save plot as", initialdir=plot_folder, initialfile=suggested, defaultextension=".png", filetypes=[("PNG Image", "*.png")], parent=self)
        if not path:
            return ""
        fig = Figure(figsize=(9.8, 6.6), dpi=100)
        ax = fig.add_subplot(111)
        if self.view_mode == "CycleCompare" and self.selected_cycles:
            plot_custom_cycles_from_sql(ax, self.sqlite_file, self.selected_cycles, self.scale)
        elif self.view_mode.lower() == "overall":
            plot_overall_from_sql(ax, self.sqlite_file, self.get_selected_summary_sheets(), mode_name, self.scale)
        else:
            plot_individual_from_sql(ax, self.sqlite_file, self.get_single_selected_summary_sheet(), mode_name, self.scale)
        fig.tight_layout()
        fig.savefig(path, dpi=300, bbox_inches="tight")
        return path


# =============================================================================
# SQL database
# =============================================================================


def get_sqlite_file_from_excel(comparison_file: str) -> str:
    return str(Path(comparison_file).with_suffix(".sqlite")) if comparison_file else ""


def ensure_sqlite_column(conn: sqlite3.Connection, table_name: str, column_name: str, column_type: str) -> None:
    cur = conn.cursor()
    cur.execute(f"PRAGMA table_info({table_name})")
    existing = [row[1] for row in cur.fetchall()]
    if column_name not in existing:
        cur.execute(f"ALTER TABLE {table_name} ADD COLUMN {column_name} {column_type}")


def initialize_database(sqlite_file: str) -> None:
    if not sqlite_file:
        return
    Path(sqlite_file).parent.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(sqlite_file)
    cur = conn.cursor()
    cur.execute("""
    CREATE TABLE IF NOT EXISTS experiments (
        experiment_id INTEGER PRIMARY KEY AUTOINCREMENT,
        summary_sheet TEXT NOT NULL UNIQUE,
        cycle_sheet TEXT,
        experiment TEXT,
        dimension TEXT,
        contamination TEXT,
        p1 TEXT,
        p2 TEXT,
        p3 TEXT,
        p4 TEXT,
        p5 TEXT,
        p6 TEXT,
        p7 TEXT,
        p8 TEXT,
        is_merged INTEGER DEFAULT 0,
        created_at TEXT
    )
    """)
    for col in ["p5", "p6", "p7", "p8"]:
        ensure_sqlite_column(conn, "experiments", col, "TEXT")
    cur.execute("""
    CREATE TABLE IF NOT EXISTS app_settings (
        key TEXT PRIMARY KEY,
        value TEXT
    )
    """)
    cur.execute("""
    CREATE TABLE IF NOT EXISTS summary_points (
        point_id INTEGER PRIMARY KEY AUTOINCREMENT,
        summary_sheet TEXT NOT NULL,
        ID REAL,
        HighLow_T_mean REAL,
        HighLow_T_std REAL,
        HighLow_q_mean REAL,
        HighLow_q_std REAL,
        HighLow_n REAL,
        LowHigh_T_mean REAL,
        LowHigh_T_std REAL,
        LowHigh_q_mean REAL,
        LowHigh_q_std REAL,
        LowHigh_n REAL
    )
    """)
    cur.execute("""
    CREATE TABLE IF NOT EXISTS cycle_points (
        point_id INTEGER PRIMARY KEY AUTOINCREMENT,
        summary_sheet TEXT NOT NULL,
        cycle_sheet TEXT,
        experiment TEXT,
        dimension TEXT,
        contamination TEXT,
        cycle TEXT,
        cycle_label TEXT,
        direction TEXT,
        V_set REAL,
        temperature REAL,
        heat_flux REAL
    )
    """)
    ensure_sqlite_column(conn, "cycle_points", "cycle_label", "TEXT")
    cur.execute("UPDATE cycle_points SET cycle_label = 'R' || cycle WHERE cycle_label IS NULL OR cycle_label = ''")
    cur.execute("CREATE INDEX IF NOT EXISTS idx_exp_summary ON experiments(summary_sheet)")
    cur.execute("CREATE INDEX IF NOT EXISTS idx_sum_summary ON summary_points(summary_sheet)")
    cur.execute("CREATE INDEX IF NOT EXISTS idx_cyc_summary ON cycle_points(summary_sheet)")
    conn.commit()
    conn.close()


def sqlite_has_experiments(sqlite_file: str) -> bool:
    if not sqlite_file or not os.path.isfile(sqlite_file):
        return False
    try:
        conn = sqlite3.connect(sqlite_file)
        n = pd.read_sql_query("SELECT COUNT(*) AS n FROM experiments", conn)["n"].iloc[0]
        conn.close()
        return int(n) > 0
    except Exception:
        return False


def sqlite_experiment_exists(sqlite_file: str, summary_sheet: str) -> bool:
    if not os.path.isfile(sqlite_file):
        return False
    conn = sqlite3.connect(sqlite_file)
    n = pd.read_sql_query("SELECT COUNT(*) AS n FROM experiments WHERE summary_sheet = ?", conn, params=(summary_sheet,))["n"].iloc[0]
    conn.close()
    return int(n) > 0


def insert_experiment_tables_to_sql(sqlite_file: str, summary_sheet: str, cycle_sheet: str, experiment: str, dimension: str, contamination: str, summary_df: pd.DataFrame, cycle_df: pd.DataFrame, is_merged: int, replace: bool = True) -> None:
    initialize_database(sqlite_file)
    sort_count, _sort_names = get_sort_parameter_config(sqlite_file)
    if sort_count <= 0:
        sort_count = 4
    sort_params = parse_sort_params(summary_sheet, sort_count)
    while len(sort_params) < 8:
        sort_params.append("")
    p1, p2, p3, p4, p5, p6, p7, p8 = sort_params[:8]
    contamination = normalize_contamination_status(contamination)
    conn = sqlite3.connect(sqlite_file)
    cur = conn.cursor()
    if replace:
        cur.execute("DELETE FROM cycle_points WHERE summary_sheet = ?", (summary_sheet,))
        cur.execute("DELETE FROM summary_points WHERE summary_sheet = ?", (summary_sheet,))
        cur.execute("DELETE FROM experiments WHERE summary_sheet = ?", (summary_sheet,))
    cur.execute("""
        INSERT INTO experiments (summary_sheet, cycle_sheet, experiment, dimension, contamination, p1, p2, p3, p4, p5, p6, p7, p8, is_merged, created_at)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    """, (summary_sheet, cycle_sheet, experiment, dimension, contamination, p1, p2, p3, p4, p5, p6, p7, p8, int(is_merged), datetime.now().strftime("%Y-%m-%d %H:%M:%S")))
    for _, r in summary_df.iterrows():
        cur.execute("""
            INSERT INTO summary_points (summary_sheet, ID, HighLow_T_mean, HighLow_T_std, HighLow_q_mean, HighLow_q_std, HighLow_n, LowHigh_T_mean, LowHigh_T_std, LowHigh_q_mean, LowHigh_q_std, LowHigh_n)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """, (summary_sheet, sql_float(r.get("ID")), sql_float(r.get("HighLow_T_mean")), sql_float(r.get("HighLow_T_std")), sql_float(r.get("HighLow_q_mean")), sql_float(r.get("HighLow_q_std")), sql_float(r.get("HighLow_n")), sql_float(r.get("LowHigh_T_mean")), sql_float(r.get("LowHigh_T_std")), sql_float(r.get("LowHigh_q_mean")), sql_float(r.get("LowHigh_q_std")), sql_float(r.get("LowHigh_n"))))
    for _, r in cycle_df.iterrows():
        cur.execute("""
            INSERT INTO cycle_points (summary_sheet, cycle_sheet, experiment, dimension, contamination, cycle, cycle_label, direction, V_set, temperature, heat_flux)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """, (
            summary_sheet,
            cycle_sheet,
            str(r.get("Experiment", experiment)),
            str(r.get("Dimension", dimension)),
            normalize_contamination_status(str(r.get("Contamination", contamination))),
            str(r.get("Cycle", "")),
            str(r.get("CycleLabel", r.get("Cycle", ""))),
            str(r.get("Direction", "")),
            sql_float(r.get("V_set")),
            sql_float(r.get("Temperature")),
            sql_float(r.get("HeatFlux")),
        ))
    conn.commit()
    conn.close()


def remove_experiments_from_sql(sqlite_file: str, selected_sheets: list[str]) -> None:
    conn = sqlite3.connect(sqlite_file)
    cur = conn.cursor()
    for sheet in selected_sheets:
        cur.execute("DELETE FROM cycle_points WHERE summary_sheet = ?", (sheet,))
        cur.execute("DELETE FROM summary_points WHERE summary_sheet = ?", (sheet,))
        cur.execute("DELETE FROM experiments WHERE summary_sheet = ?", (sheet,))
    conn.commit()
    conn.close()


def get_experiments_meta_from_sql(sqlite_file: str, selected_sheets: list[str]) -> list[dict[str, Any]]:
    if not selected_sheets:
        return []
    conn = sqlite3.connect(sqlite_file)
    q = ",".join("?" for _ in selected_sheets)
    df = pd.read_sql_query(f"SELECT * FROM experiments WHERE summary_sheet IN ({q})", conn, params=selected_sheets)
    conn.close()
    by_name = {str(r["summary_sheet"]): dict(r) for _, r in df.iterrows()}
    return [by_name[s] for s in selected_sheets if s in by_name]


def read_table_rows_from_sql(sqlite_file: str) -> list[TableRow]:
    if not os.path.isfile(sqlite_file):
        return []
    conn = sqlite3.connect(sqlite_file)
    df = pd.read_sql_query("SELECT * FROM experiments ORDER BY summary_sheet", conn)
    conn.close()
    out: list[TableRow] = []
    for _, r in df.iterrows():
        sheet = str(r["summary_sheet"])
        out.append(TableRow("Comparison sheet", sheet, "ADDED", sheet_name=sheet, exp_num=parse_experiment_number(sheet), contamination=normalize_contamination_status(r.get("contamination", ""))))
    return out


def get_cycles_for_experiment_from_sql(sqlite_file: str, summary_sheet: str) -> list[dict[str, str]]:
    if not sqlite_file or not os.path.isfile(sqlite_file):
        return []
    conn = sqlite3.connect(sqlite_file)
    df = pd.read_sql_query("""
        SELECT cycle, cycle_label, direction
        FROM cycle_points
        WHERE summary_sheet = ?
        GROUP BY cycle, cycle_label, direction
        ORDER BY CAST(cycle AS REAL)
    """, conn, params=(summary_sheet,))
    conn.close()
    out = []
    for _, r in df.iterrows():
        out.append({
            "cycle": str(r.get("cycle", "")),
            "cycle_label": str(r.get("cycle_label", "") or f"R{r.get('cycle', '')}"),
            "direction": str(r.get("direction", "")),
        })
    return out


def rename_experiment_in_sql(sqlite_file: str, old_summary: str, exp_num: str, new_dimension: str) -> None:
    meta = get_experiments_meta_from_sql(sqlite_file, [old_summary])
    if not meta:
        raise RuntimeError("Selected experiment not found in SQL.")
    new_summary = make_sheet_name(f"T{exp_num}_", sanitize_sheet_middle_text(new_dimension), "")
    new_cycle = make_sheet_name(f"C{exp_num}_", sanitize_sheet_middle_text(new_dimension), "")
    if new_summary != old_summary and sqlite_experiment_exists(sqlite_file, new_summary):
        raise RuntimeError(f"Experiment already exists: {new_summary}")
    p1, p2, p3, p4 = parse_sort_params(new_summary)
    conn = sqlite3.connect(sqlite_file)
    cur = conn.cursor()
    cur.execute("UPDATE experiments SET summary_sheet = ?, cycle_sheet = ?, dimension = ?, p1 = ?, p2 = ?, p3 = ?, p4 = ? WHERE summary_sheet = ?", (new_summary, new_cycle, new_dimension, p1, p2, p3, p4, old_summary))
    cur.execute("UPDATE summary_points SET summary_sheet = ? WHERE summary_sheet = ?", (new_summary, old_summary))
    cur.execute("UPDATE cycle_points SET summary_sheet = ?, cycle_sheet = ?, dimension = ? WHERE summary_sheet = ?", (new_summary, new_cycle, new_dimension, old_summary))
    conn.commit()
    conn.close()


# =============================================================================
# Add and merge logic
# =============================================================================


def process_raw_experiment_to_sql(raw_file: str, exp_number: str, dimension_name: str, contamination_status: str, sqlite_file: str) -> dict[str, str]:
    summary_sheet, cycle_sheet = create_unique_sql_sheet_pair(sqlite_file, exp_number, dimension_name)
    summary_df, cycle_df = build_tables_from_raw_excel(raw_file, exp_number, dimension_name, contamination_status, summary_sheet)
    insert_experiment_tables_to_sql(sqlite_file, summary_sheet, cycle_sheet, f"T{exp_number}", dimension_name, contamination_status, summary_df, cycle_df, is_merged=0, replace=True)
    return {"summary_sheet": summary_sheet, "cycle_sheet": cycle_sheet}


def build_tables_from_raw_excel(raw_file: str, exp_number: str, dimension_name: str, contamination_status: str, summary_sheet: str) -> tuple[pd.DataFrame, pd.DataFrame]:
    sheets = local_sheet_names(raw_file)
    sheet_info = []
    for s in sheets:
        m = re.fullmatch(r"Exp_Results?_set\s*(\d+)", s.strip())
        if m:
            sheet_info.append((int(m.group(1)), s))
    if not sheet_info:
        raise RuntimeError('No sheets like "Exp_Result_set*" or "Exp_Results_set*" were found.')
    sheet_info.sort(key=lambda x: x[0])
    data = []
    for cycle, sheet in sheet_info:
        tbl = pd.read_excel(raw_file, sheet_name=sheet)
        missing = [c for c in ["V_set", "Avg_q_raw", "Avg_T_raw"] if c not in tbl.columns]
        if missing:
            raise RuntimeError(f"Sheet {sheet} is missing: {', '.join(missing)}")
        work = pd.DataFrame({
            "V_set": force_numeric_column(tbl["V_set"]),
            "Avg_q_raw": force_numeric_column(tbl["Avg_q_raw"]),
            "Avg_T_raw": force_numeric_column(tbl["Avg_T_raw"]),
        })
        valid = np.isfinite(work["V_set"]) & (work["V_set"] >= 0) & np.isfinite(work["Avg_T_raw"]) & np.isfinite(work["Avg_q_raw"]) & (work["Avg_T_raw"] > 100)
        work = work.loc[valid].sort_values("V_set")
        if not work.empty:
            data.append({"cycle": cycle, "V": work["V_set"].to_numpy(float), "T": work["Avg_T_raw"].to_numpy(float), "q": work["Avg_q_raw"].to_numpy(float)})
    if not data:
        raise RuntimeError("No valid data remained after filters.")
    high = build_group_stats_by_vset(data, [int(d["cycle"]) % 2 == 1 for d in data])
    low = build_group_stats_by_vset(data, [int(d["cycle"]) % 2 == 0 for d in data])
    summary_df = build_summary_table(high, low)
    rows = []
    contamination = normalize_contamination_status(contamination_status)
    for d in data:
        direction = "HighLow" if int(d["cycle"]) % 2 == 1 else "LowHigh"
        n = len(d["V"])
        rows.append(pd.DataFrame({
            "SummarySheet": [summary_sheet] * n,
            "Experiment": [f"T{exp_number}"] * n,
            "Dimension": [dimension_name] * n,
            "Contamination": [contamination] * n,
            "Cycle": [str(d["cycle"])] * n,
            "CycleLabel": [f"R{d['cycle']}"] * n,
            "Direction": [direction] * n,
            "V_set": d["V"],
            "Temperature": d["T"],
            "HeatFlux": d["q"],
        }))
    cycle_df = pd.concat(rows, ignore_index=True) if rows else pd.DataFrame()
    return summary_df, cycle_df


def merge_experiments_in_sql(sqlite_file: str, selected_sheets: list[str], merged_summary: str, merged_cycle: str) -> None:
    meta = get_experiments_meta_from_sql(sqlite_file, selected_sheets)
    if len(meta) != len(selected_sheets):
        raise RuntimeError("Could not find all selected experiments in SQL.")
    sort_count, _sort_names = get_sort_parameter_config(sqlite_file)
    if sort_count <= 0:
        sort_count = 4
    params = {tuple(str(m.get(f"p{i}", "")) for i in range(1, sort_count + 1)) for m in meta}
    if len(params) != 1:
        raise RuntimeError("Selected experiments do not have the same sorting parameter values.")
    conn = sqlite3.connect(sqlite_file)
    merged_parts = []
    h_counter = 1
    l_counter = 2
    test_labels = []
    contamination_values = []
    for sheet, m in zip(selected_sheets, meta):
        test_label = normalize_test_label(m.get("experiment") or sheet)
        test_labels.append(test_label)
        contamination_values.append(normalize_contamination_status(m.get("contamination", "")))
        df = pd.read_sql_query("""
            SELECT experiment AS Experiment, dimension AS Dimension, contamination AS Contamination,
                   cycle AS Cycle, cycle_label AS CycleLabel, direction AS Direction,
                   V_set, temperature AS Temperature, heat_flux AS HeatFlux
            FROM cycle_points
            WHERE summary_sheet = ?
        """, conn, params=(sheet,))
        if df.empty:
            continue
        for direction_name in ["HighLow", "LowHigh"]:
            part = df[df["Direction"].astype(str).eq(direction_name)].copy()
            if part.empty:
                continue
            cycle_values = sorted(part["Cycle"].astype(str).unique().tolist(), key=cycle_sort_key)
            for old_cycle in cycle_values:
                idx = part["Cycle"].astype(str).eq(str(old_cycle))
                new_cycle = h_counter if direction_name == "HighLow" else l_counter
                if direction_name == "HighLow":
                    h_counter += 2
                else:
                    l_counter += 2
                tmp = part.loc[idx].copy()
                tmp["Cycle"] = str(new_cycle)
                tmp["CycleLabel"] = f"R{new_cycle}(T{test_label}_R{old_cycle})"
                tmp["Experiment"] = f"T{'&'.join(test_labels)}"
                merged_parts.append(tmp)
    conn.close()
    if not merged_parts:
        raise RuntimeError("No cycle data found to merge.")
    cycle_df = pd.concat(merged_parts, ignore_index=True)
    merged_exp = f"T{'&'.join(test_labels)}"
    merged_dim = get_dimension_part_from_summary_sheet(merged_summary)
    contamination = "Contaminated" if "Contaminated" in contamination_values else "Non-contaminated"
    cycle_df["SummarySheet"] = merged_summary
    cycle_df["Experiment"] = merged_exp
    cycle_df["Dimension"] = merged_dim
    cycle_df["Contamination"] = contamination
    data = []
    for c in sorted(pd.to_numeric(cycle_df["Cycle"], errors="coerce").dropna().unique()):
        part = cycle_df[pd.to_numeric(cycle_df["Cycle"], errors="coerce").eq(c)].copy()
        data.append({
            "cycle": int(c),
            "V": pd.to_numeric(part["V_set"], errors="coerce").to_numpy(float),
            "T": pd.to_numeric(part["Temperature"], errors="coerce").to_numpy(float),
            "q": pd.to_numeric(part["HeatFlux"], errors="coerce").to_numpy(float),
        })
    high = build_group_stats_by_vset(data, [int(d["cycle"]) % 2 == 1 for d in data])
    low = build_group_stats_by_vset(data, [int(d["cycle"]) % 2 == 0 for d in data])
    summary_df = build_summary_table(high, low)
    insert_experiment_tables_to_sql(sqlite_file, merged_summary, merged_cycle, merged_exp, merged_dim, contamination, summary_df, cycle_df, is_merged=1, replace=True)


# =============================================================================
# Excel import/export mirror
# =============================================================================


def export_excel_from_sql(sqlite_file: str, comparison_file: str) -> None:
    if not os.path.isfile(sqlite_file):
        raise FileNotFoundError(f"SQLite file not found: {sqlite_file}")
    conn = sqlite3.connect(sqlite_file)
    experiments = pd.read_sql_query("SELECT * FROM experiments ORDER BY summary_sheet", conn)
    if experiments.empty:
        conn.close()
        Path(comparison_file).parent.mkdir(parents=True, exist_ok=True)
        pd.DataFrame().to_excel(comparison_file, index=False)
        return
    Path(comparison_file).parent.mkdir(parents=True, exist_ok=True)
    if os.path.isfile(comparison_file):
        try:
            os.remove(comparison_file)
        except PermissionError:
            conn.close()
            raise RuntimeError("Close Comparison.xlsx in Excel before exporting from SQL.")
    index_rows = []
    with pd.ExcelWriter(comparison_file, engine="openpyxl") as writer:
        for _, exp in experiments.iterrows():
            summary_sheet = str(exp["summary_sheet"])
            cycle_sheet = str(exp["cycle_sheet"])
            summary_df = pd.read_sql_query("""
                SELECT ID, HighLow_T_mean, HighLow_T_std, HighLow_q_mean, HighLow_q_std, HighLow_n,
                       LowHigh_T_mean, LowHigh_T_std, LowHigh_q_mean, LowHigh_q_std, LowHigh_n
                FROM summary_points
                WHERE summary_sheet = ?
                ORDER BY ID
            """, conn, params=(summary_sheet,))
            cycle_df = pd.read_sql_query("""
                SELECT summary_sheet AS SummarySheet, experiment AS Experiment, dimension AS Dimension,
                       contamination AS Contamination, cycle AS Cycle, cycle_label AS CycleLabel,
                       direction AS Direction, V_set, temperature AS Temperature, heat_flux AS HeatFlux
                FROM cycle_points
                WHERE summary_sheet = ?
                ORDER BY direction, CAST(cycle AS REAL), V_set
            """, conn, params=(summary_sheet,))
            summary_df.to_excel(writer, sheet_name=summary_sheet[:31], index=False)
            cycle_df.to_excel(writer, sheet_name=cycle_sheet[:31], index=False)
            index_rows.append({
                "DateTime": exp.get("created_at", ""),
                "Experiment": exp.get("experiment", ""),
                "Dimension": exp.get("dimension", ""),
                "Contamination": exp.get("contamination", ""),
                "SummarySheet": summary_sheet,
                "CycleSheet": cycle_sheet,
            })
        pd.DataFrame(index_rows).to_excel(writer, sheet_name="APP_INDEX", index=False)
    conn.close()


def rebuild_sql_from_excel(comparison_file: str, sqlite_file: str) -> None:
    if not os.path.isfile(comparison_file):
        raise FileNotFoundError(comparison_file)
    initialize_database(sqlite_file)
    conn = sqlite3.connect(sqlite_file)
    cur = conn.cursor()
    cur.execute("DELETE FROM cycle_points")
    cur.execute("DELETE FROM summary_points")
    cur.execute("DELETE FROM experiments")
    conn.commit()
    conn.close()
    sheets = local_sheet_names(comparison_file)
    summary_sheets = sort_sheet_names_by_experiment([s for s in sheets if re.match(r"^T\d+", s, re.IGNORECASE)])
    index_df = read_excel_index(comparison_file)
    for summary_sheet in summary_sheets:
        cycle_sheet = find_cycle_sheet_for_summary(comparison_file, summary_sheet, sheets, index_df)
        try:
            summary_df = pd.read_excel(comparison_file, sheet_name=summary_sheet)
        except Exception:
            continue
        cycle_df = pd.DataFrame()
        if cycle_sheet:
            try:
                cycle_df = pd.read_excel(comparison_file, sheet_name=cycle_sheet)
            except Exception:
                cycle_df = pd.DataFrame()
        meta = metadata_from_excel_index_or_name(index_df, summary_sheet)
        insert_experiment_tables_to_sql(sqlite_file, summary_sheet, cycle_sheet, meta["experiment"], meta["dimension"], meta["contamination"], summary_df, normalize_cycle_df_for_sql(cycle_df), is_merged=1 if "&" in summary_sheet else 0, replace=True)


def normalize_cycle_df_for_sql(df: pd.DataFrame) -> pd.DataFrame:
    if df.empty:
        return df
    out = df.copy()
    out = out.rename(columns={
        "temperature": "Temperature",
        "heat_flux": "HeatFlux",
        "direction": "Direction",
        "cycle": "Cycle",
        "cycle_label": "CycleLabel",
        "experiment": "Experiment",
        "dimension": "Dimension",
        "contamination": "Contamination",
    })
    if "CycleLabel" not in out.columns and "Cycle" in out.columns:
        out["CycleLabel"] = out["Cycle"].apply(lambda x: f"R{x}")
    return out


# =============================================================================
# Plotting
# =============================================================================


def plot_overall_from_sql(ax: Any, sqlite_file: str, selected_sheets: list[str], mode_name: str, scale: Scale) -> dict[str, Any]:
    ax.clear()
    modes = expand_mode_list(mode_name)
    mode_text = mode_name_to_text(mode_name)
    colors, markers = default_plot_style()
    handles = []
    x_all: list[float] = []
    y_all: list[float] = []
    any_data = False
    counter = 0
    conn = sqlite3.connect(sqlite_file)
    for sheet in selected_sheets:
        tbl = pd.read_sql_query("SELECT * FROM summary_points WHERE summary_sheet = ? ORDER BY ID", conn, params=(sheet,))
        if tbl.empty:
            continue
        for mode in modes:
            prefix = "HighLow" if mode == "HighLow" else "LowHigh"
            label_dir = "H2L" if mode == "HighLow" else "L2H"
            ID = force_numeric_column(tbl["ID"])
            T = force_numeric_column(tbl[f"{prefix}_T_mean"])
            Ts = force_numeric_column(tbl[f"{prefix}_T_std"])
            q = force_numeric_column(tbl[f"{prefix}_q_mean"])
            qs = force_numeric_column(tbl[f"{prefix}_q_std"])
            valid = np.isfinite(ID) & (ID >= 0) & np.isfinite(T) & np.isfinite(q) & np.isfinite(Ts) & np.isfinite(qs)
            if scale.x is not None:
                valid &= (T >= scale.x[0]) & (T <= scale.x[1])
            if scale.y is not None:
                valid &= (q >= scale.y[0]) & (q <= scale.y[1])
            if scale.v is not None:
                valid &= (ID >= scale.v[0]) & (ID <= scale.v[1])
            ID, T, Ts, q, qs = ID[valid], T[valid], Ts[valid], q[valid], qs[valid]
            if ID.size == 0:
                continue
            order = np.argsort(ID)
            T, Ts, q, qs = T[order], Ts[order], q[order], qs[order]
            counter += 1
            color = colors[(counter - 1) % len(colors)]
            line_color = lighten_color(color, 0.7)
            marker = markers[(counter - 1) % len(markers)]
            label = sheet if len(modes) == 1 else f"{sheet} - {label_dir}"
            handle = ax.errorbar(T, q, xerr=Ts, yerr=qs, fmt=marker, markersize=8, markerfacecolor=color, markeredgecolor=color, ecolor=line_color, elinewidth=1.2, capsize=3, linestyle="none", label=label)
            ax.plot(T, q, "--", linewidth=1.5, color=line_color)
            handles.append(handle)
            x_all.extend((T - Ts).tolist())
            x_all.extend((T + Ts).tolist())
            y_all.extend((q - qs).tolist())
            y_all.extend((q + qs).tolist())
            any_data = True
    conn.close()
    ax.set_xlabel("Temperature (°C)", fontsize=13, fontweight="bold")
    ax.set_ylabel("Heat Flux (W/cm²)", fontsize=13, fontweight="bold")
    ax.set_title((selected_sheets[0] + " - " if len(selected_sheets) == 1 else "") + f"Overall {mode_text}{build_scale_note(scale)}", fontsize=14, fontweight="bold")
    style_axes(ax)
    if any_data:
        if scale.x is not None:
            ax.set_xlim(scale.x)
        else:
            apply_auto_limit(ax, np.array(x_all), "x")
        if scale.y is not None:
            ax.set_ylim(scale.y)
        else:
            apply_auto_limit(ax, np.array(y_all), "y")
        if handles:
            ax.legend(handles=handles, loc="best", frameon=False, fontsize=9)
    else:
        ax.set_title(f"No data available - Overall {mode_text}")
    return {"any_data_plotted": any_data}


def plot_individual_from_sql(ax: Any, sqlite_file: str, summary_sheet: str, mode_name: str, scale: Scale) -> dict[str, Any]:
    ax.clear()
    modes = expand_mode_list(mode_name)
    mode_text = mode_name_to_text(mode_name)
    conn = sqlite3.connect(sqlite_file)
    tbl = pd.read_sql_query("SELECT * FROM cycle_points WHERE summary_sheet = ?", conn, params=(summary_sheet,))
    conn.close()
    if tbl.empty:
        ax.set_title(f"No cycle data found for {summary_sheet}")
        ax.grid(True)
        return {"any_data_plotted": False}
    colors, markers = default_plot_style()
    handles = []
    x_all: list[float] = []
    y_all: list[float] = []
    any_data = False
    counter = 0
    for mode in modes:
        direction = "HighLow" if mode == "HighLow" else "LowHigh"
        dir_label = "H2L" if mode == "HighLow" else "L2H"
        part = tbl[tbl["direction"].astype(str).eq(direction)].copy()
        if part.empty:
            continue
        for cycle_value in sorted(part["cycle"].astype(str).unique().tolist(), key=cycle_sort_key):
            cdf = part[part["cycle"].astype(str).eq(cycle_value)].copy()
            v = force_numeric_column(cdf["V_set"])
            T = force_numeric_column(cdf["temperature"])
            q = force_numeric_column(cdf["heat_flux"])
            valid = np.isfinite(v) & (v >= 0) & np.isfinite(T) & np.isfinite(q)
            if scale.x is not None:
                valid &= (T >= scale.x[0]) & (T <= scale.x[1])
            if scale.y is not None:
                valid &= (q >= scale.y[0]) & (q <= scale.y[1])
            if scale.v is not None:
                valid &= (v >= scale.v[0]) & (v <= scale.v[1])
            v, T, q = v[valid], T[valid], q[valid]
            if T.size == 0:
                continue
            order = np.argsort(v)
            T, q = T[order], q[order]
            label_series = cdf["cycle_label"].dropna().astype(str).iloc[0] if "cycle_label" in cdf.columns and not cdf["cycle_label"].dropna().empty else f"R{cycle_value}"
            label = f"{dir_label} {label_series}" if len(modes) > 1 else label_series
            counter += 1
            color = colors[(counter - 1) % len(colors)]
            line_color = lighten_color(color, 0.6)
            marker = markers[(counter - 1) % len(markers)]
            (handle,) = ax.plot(T, q, "--", linewidth=1.5, color=line_color, marker=marker, markersize=8, markerfacecolor=color, markeredgecolor=color, label=label)
            handles.append(handle)
            x_all.extend(T.tolist())
            y_all.extend(q.tolist())
            any_data = True
    ax.set_xlabel("Temperature (°C)", fontsize=13, fontweight="bold")
    ax.set_ylabel("Heat Flux (W/cm²)", fontsize=13, fontweight="bold")
    ax.set_title(f"{summary_sheet} - Individual Cycles - {mode_text}{build_scale_note(scale)}", fontsize=14, fontweight="bold")
    style_axes(ax)
    if any_data:
        if scale.x is not None:
            ax.set_xlim(scale.x)
        else:
            apply_auto_limit(ax, np.array(x_all), "x")
        if scale.y is not None:
            ax.set_ylim(scale.y)
        else:
            apply_auto_limit(ax, np.array(y_all), "y")
        if handles:
            ax.legend(handles=handles, loc="best", frameon=False, fontsize=9)
    else:
        ax.set_title(f"No {mode_text} cycle data for {summary_sheet}")
    return {"any_data_plotted": any_data}


def plot_custom_cycles_from_sql(ax: Any, sqlite_file: str, selected_cycles: list[dict[str, str]], scale: Scale) -> dict[str, Any]:
    ax.clear()
    colors, markers = default_plot_style()
    handles = []
    x_all: list[float] = []
    y_all: list[float] = []
    any_data = False
    conn = sqlite3.connect(sqlite_file)
    for i, item in enumerate(selected_cycles):
        sheet = item["summary_sheet"]
        cycle_num = item["cycle"]
        df = pd.read_sql_query("""
            SELECT cycle, cycle_label, direction, V_set, temperature, heat_flux
            FROM cycle_points
            WHERE summary_sheet = ? AND CAST(cycle AS TEXT) = CAST(? AS TEXT)
            ORDER BY V_set
        """, conn, params=(sheet, cycle_num))
        if df.empty:
            continue
        v = force_numeric_column(df["V_set"])
        T = force_numeric_column(df["temperature"])
        q = force_numeric_column(df["heat_flux"])
        valid = np.isfinite(v) & (v >= 0) & np.isfinite(T) & np.isfinite(q)
        if scale.x is not None:
            valid &= (T >= scale.x[0]) & (T <= scale.x[1])
        if scale.y is not None:
            valid &= (q >= scale.y[0]) & (q <= scale.y[1])
        if scale.v is not None:
            valid &= (v >= scale.v[0]) & (v <= scale.v[1])
        v, T, q = v[valid], T[valid], q[valid]
        if T.size == 0:
            continue
        order = np.argsort(v)
        T, q = T[order], q[order]
        direction = str(df["direction"].iloc[0])
        direction_label = "H2L" if direction == "HighLow" else "L2H"
        cycle_label = str(df["cycle_label"].dropna().iloc[0]) if "cycle_label" in df.columns and not df["cycle_label"].dropna().empty else f"R{cycle_num}"
        color = colors[i % len(colors)]
        line_color = lighten_color(color, 0.6)
        marker = markers[i % len(markers)]
        label = f"{sheet}_{cycle_label} ({direction_label})"
        (handle,) = ax.plot(T, q, "--", linewidth=1.5, color=line_color, marker=marker, markersize=8, markerfacecolor=color, markeredgecolor=color, label=label)
        handles.append(handle)
        x_all.extend(T.tolist())
        y_all.extend(q.tolist())
        any_data = True
    conn.close()
    ax.set_xlabel("Temperature (°C)", fontsize=13, fontweight="bold")
    ax.set_ylabel("Heat Flux (W/cm²)", fontsize=13, fontweight="bold")
    ax.set_title(f"Selected Cycle Comparison{build_scale_note(scale)}", fontsize=14, fontweight="bold")
    style_axes(ax)
    if any_data:
        if scale.x is not None:
            ax.set_xlim(scale.x)
        else:
            apply_auto_limit(ax, np.array(x_all), "x")
        if scale.y is not None:
            ax.set_ylim(scale.y)
        else:
            apply_auto_limit(ax, np.array(y_all), "y")
        if handles:
            ax.legend(handles=handles, loc="best", frameon=False, fontsize=9)
    else:
        ax.set_title("No valid data for selected cycles")
    return {"any_data_plotted": any_data}


# =============================================================================
# Stats
# =============================================================================


def build_group_stats_by_vset(data: list[dict[str, Any]], mask: list[bool]) -> dict[str, Any]:
    selected = [d for d, keep in zip(data, mask) if keep]
    empty = {"V": np.array([]), "T_mean": np.array([]), "T_std": np.array([]), "q_mean": np.array([]), "q_std": np.array([]), "n_per_v": np.array([])}
    if not selected:
        return empty
    all_v, all_t, all_q = [], [], []
    for d in selected:
        v = np.asarray(d["V"], float)
        t = np.asarray(d["T"], float)
        q = np.asarray(d["q"], float)
        valid = np.isfinite(v) & (v >= 0) & np.isfinite(t) & np.isfinite(q)
        all_v.extend(v[valid])
        all_t.extend(t[valid])
        all_q.extend(q[valid])
    if not all_v:
        return empty
    all_v = np.array(all_v, float)
    all_t = np.array(all_t, float)
    all_q = np.array(all_q, float)
    unique_v = np.sort(np.unique(all_v))
    t_mean, t_std, q_mean, q_std, n_per_v = [], [], [], [], []
    for v_id in unique_v:
        idx = all_v == v_id
        tv = all_t[idx]
        qv = all_q[idx]
        good = np.isfinite(tv) & np.isfinite(qv)
        tv, qv = tv[good], qv[good]
        n_per_v.append(len(tv))
        if len(tv) == 0:
            t_mean.append(np.nan); t_std.append(np.nan); q_mean.append(np.nan); q_std.append(np.nan)
        else:
            t_mean.append(np.mean(tv)); q_mean.append(np.mean(qv))
            t_std.append(np.std(tv, ddof=1) if len(tv) > 1 else 0.0)
            q_std.append(np.std(qv, ddof=1) if len(qv) > 1 else 0.0)
    return {"V": unique_v, "T_mean": np.array(t_mean), "T_std": np.array(t_std), "q_mean": np.array(q_mean), "q_std": np.array(q_std), "n_per_v": np.array(n_per_v)}


def build_summary_table(high: dict[str, Any], low: dict[str, Any]) -> pd.DataFrame:
    all_id = np.union1d(high["V"], low["V"])
    all_id = np.sort(all_id)
    out = pd.DataFrame({
        "ID": all_id,
        "HighLow_T_mean": np.nan,
        "HighLow_T_std": np.nan,
        "HighLow_q_mean": np.nan,
        "HighLow_q_std": np.nan,
        "HighLow_n": np.nan,
        "LowHigh_T_mean": np.nan,
        "LowHigh_T_std": np.nan,
        "LowHigh_q_mean": np.nan,
        "LowHigh_q_std": np.nan,
        "LowHigh_n": np.nan,
    })
    for prefix, stats in [("HighLow", high), ("LowHigh", low)]:
        mapping = {float(v): i for i, v in enumerate(stats["V"])}
        for i, v in enumerate(all_id):
            j = mapping.get(float(v))
            if j is not None:
                out.loc[i, f"{prefix}_T_mean"] = stats["T_mean"][j]
                out.loc[i, f"{prefix}_T_std"] = stats["T_std"][j]
                out.loc[i, f"{prefix}_q_mean"] = stats["q_mean"][j]
                out.loc[i, f"{prefix}_q_std"] = stats["q_std"][j]
                out.loc[i, f"{prefix}_n"] = stats["n_per_v"][j]
    return out


# =============================================================================
# Helpers
# =============================================================================


def default_comparison_file() -> str:
    candidate = os.path.join(os.getcwd(), "Comparison", "Comparison.xlsx")
    return candidate if os.path.isfile(candidate) else ""


def local_sheet_names(excel_file: str) -> list[str]:
    if not os.path.isfile(excel_file):
        return []
    try:
        return list(pd.ExcelFile(excel_file).sheet_names)
    except Exception:
        return []


def read_excel_index(comparison_file: str) -> pd.DataFrame:
    try:
        if "APP_INDEX" in local_sheet_names(comparison_file):
            return pd.read_excel(comparison_file, sheet_name="APP_INDEX")
    except Exception:
        pass
    return pd.DataFrame()


def metadata_from_excel_index_or_name(index_df: pd.DataFrame, summary_sheet: str) -> dict[str, str]:
    exp_num = parse_experiment_number(summary_sheet)
    experiment = f"T{exp_num}" if exp_num else ""
    dimension = get_dimension_part_from_summary_sheet(summary_sheet)
    contamination = "Non-contaminated"
    if not index_df.empty and {"SummarySheet", "Experiment", "Dimension", "Contamination"}.issubset(index_df.columns):
        match = index_df["SummarySheet"].astype(str).eq(summary_sheet)
        if match.any():
            row = index_df.loc[match].iloc[-1]
            experiment = str(row.get("Experiment", experiment))
            dimension = str(row.get("Dimension", dimension))
            contamination = normalize_contamination_status(row.get("Contamination", contamination))
    return {"experiment": experiment, "dimension": dimension, "contamination": contamination}


def find_cycle_sheet_for_summary(comparison_file: str, summary_sheet: str, sheets: list[str], index_df: pd.DataFrame) -> str:
    if not index_df.empty and {"SummarySheet", "CycleSheet"}.issubset(index_df.columns):
        match = index_df["SummarySheet"].astype(str).eq(summary_sheet)
        if match.any():
            candidate = str(index_df.loc[match, "CycleSheet"].iloc[-1])
            if candidate in sheets:
                return candidate
    exp_num = parse_experiment_number(summary_sheet)
    if exp_num:
        for s in sheets:
            if re.match(rf"^C{re.escape(exp_num)}_", s, re.IGNORECASE):
                return s
    return ""


def get_raw_folder_from_comparison(comparison_file: str) -> str:
    if comparison_file:
        p = Path(comparison_file)
        if p.parent.name.lower() == "comparison":
            return str(p.parent.parent)
        return str(p.parent)
    return os.getcwd()


def list_raw_excel_files(folder: str) -> list[str]:
    if not folder or not os.path.isdir(folder):
        return []
    out = []
    for name in os.listdir(folder):
        low = name.lower()
        if low.startswith("~$") or not (low.endswith(".xlsx") or low.endswith(".xls")) or low == "comparison.xlsx":
            continue
        out.append(os.path.join(folder, name))
    return sorted(out, key=lambda p: Path(p).name.lower())


def create_unique_sql_sheet_pair(sqlite_file: str, exp_number: str, dimension_name: str) -> tuple[str, str]:
    clean = sanitize_sheet_middle_text(dimension_name)
    summary = make_sheet_name(f"T{exp_number}_", clean, "")
    cycle = make_sheet_name(f"C{exp_number}_", clean, "")
    if sqlite_experiment_exists(sqlite_file, summary):
        raise RuntimeError(f"Experiment already exists in SQL: {summary}")
    return summary, cycle


def make_sheet_name(prefix: str, middle_text: str, suffix: str) -> str:
    name = f"{prefix}{middle_text}{suffix}"
    if len(name) > 31:
        raise RuntimeError(f"Excel sheet names cannot be longer than 31 characters. Requested: {name}")
    return name


def sanitize_sheet_middle_text(text: str) -> str:
    clean = str(text)
    for ch in ['\\', '/', '*', '?', ':', '[', ']']:
        clean = clean.replace(ch, "_")
    clean = re.sub(r"\s+", "_", clean.strip())
    clean = re.sub(r"_+", "_", clean).strip("_")
    return clean or "Experiment"


def parse_experiment_number(text: str) -> str:
    m = re.search(r"T(\d+)", str(text), re.IGNORECASE)
    return m.group(1) if m else ""


def parse_sort_params(summary_sheet: str, count: int = 4) -> list[str]:
    parts = str(summary_sheet).split("_")
    return [parts[i] if len(parts) > i else "" for i in range(1, count + 1)]


def get_dimension_part_from_summary_sheet(summary_sheet: str) -> str:
    m = re.match(r"^T[^_]+_(.*)$", str(summary_sheet), re.IGNORECASE)
    return m.group(1) if m else str(summary_sheet)


def get_row_parameter_value(row: TableRow, param_index: int) -> str:
    parts = str(row.name).split("_")
    return parts[param_index] if len(parts) > param_index else ""


def normalize_test_label(value: Any) -> str:
    s = str(value).strip()
    m = re.search(r"T?(\d+)", s, re.IGNORECASE)
    return m.group(1) if m else sanitize_sheet_middle_text(s)


def normalize_contamination_status(value: Any) -> str:
    s = str(value).strip().lower()
    if s in {"contaminated", "contam", "yes", "true", "1"}:
        return "Contaminated"
    return "Non-contaminated"


def sql_float(value: Any) -> Optional[float]:
    try:
        if value is None or pd.isna(value):
            return None
        x = float(value)
        return x if np.isfinite(x) else None
    except Exception:
        return None


def force_numeric_column(series: Any) -> np.ndarray:
    return pd.to_numeric(series, errors="coerce").to_numpy(dtype=float)


def cycle_sort_key(x: Any) -> tuple[int, float, str]:
    try:
        return (0, float(x), str(x))
    except Exception:
        return (1, 0.0, str(x))


def sort_sheet_names_by_experiment(names: list[str]) -> list[str]:
    return sorted(names, key=lambda s: (int(parse_experiment_number(s)) if parse_experiment_number(s).isdigit() else 10**9, s.lower()))


def parse_range(min_text: str, max_text: str, label: str) -> tuple[tuple[float, float], bool]:
    min_text, max_text = min_text.strip(), max_text.strip()
    if not min_text and not max_text:
        return (0.0, 0.0), True
    if not min_text or not max_text:
        raise ValueError(f"{label}: enter both min and max, or leave both blank.")
    lo, hi = float(min_text), float(max_text)
    if lo >= hi:
        raise ValueError(f"{label}: min must be smaller than max.")
    return (lo, hi), False


def normalize_filter_selection(values: list[str]) -> list[str]:
    vals = [str(v) for v in values if str(v)]
    if not vals:
        return ["All"]
    if "All" in vals and len(vals) > 1:
        vals = [v for v in vals if v != "All"]
    return unique_stable(vals)


def is_all_filter(values: list[str]) -> bool:
    vals = normalize_filter_selection(values)
    return len(vals) == 1 and vals[0] == "All"


def sort_filter_values(values: list[str]) -> list[str]:
    vals = [v for v in unique_stable(values) if v != ""]
    def key(v: str):
        try:
            return (0, float(v), v)
        except Exception:
            return (1, 0.0, v.lower())
    return sorted(vals, key=key)


def unique_stable(values: list[Any] | Any) -> list[Any]:
    seen = set()
    out = []
    for v in values:
        k = str(v)
        if k not in seen:
            seen.add(k)
            out.append(v)
    return out


def expand_mode_list(mode_name: str) -> list[str]:
    low = mode_name.lower()
    if low == "both":
        return ["HighLow", "LowHigh"]
    if low == "lowhigh":
        return ["LowHigh"]
    return ["HighLow"]


def mode_name_to_text(mode_name: str) -> str:
    low = mode_name.lower()
    if low == "lowhigh":
        return "Low to High"
    if low == "both":
        return "H2L & L2H"
    return "High to Low"


def default_plot_style() -> tuple[list[str], list[str]]:
    return (["#1f77b4", "#ff7f0e", "#2ca02c", "#d62728", "#9467bd", "#8c564b", "#e377c2", "#7f7f7f", "#bcbd22", "#17becf"], ["o", "s", "^", "d", "v", ">", "<", "p", "h", "x"])


def lighten_color(color: Any, amount: float = 0.5) -> Any:
    try:
        import matplotlib.colors as mc
        c = mc.to_rgb(color)
        return tuple(1 - amount * (1 - x) for x in c)
    except Exception:
        return color


def style_axes(ax: Any) -> None:
    ax.grid(True, linestyle=":", linewidth=0.8)
    ax.tick_params(axis="both", labelsize=10)


def apply_auto_limit(ax: Any, values: np.ndarray, axis: str) -> None:
    values = np.asarray(values, float)
    values = values[np.isfinite(values)]
    if values.size == 0:
        return
    lo, hi = float(np.min(values)), float(np.max(values))
    pad = abs(lo) * 0.05 if math.isclose(lo, hi) and lo else ((hi - lo) * 0.08 if not math.isclose(lo, hi) else 1.0)
    if axis == "x":
        ax.set_xlim(lo - pad, hi + pad)
    else:
        ax.set_ylim(lo - pad, hi + pad)


def build_scale_note(scale: Scale) -> str:
    notes = []
    if scale.x is not None:
        notes.append(f"T {scale.x[0]:g}-{scale.x[1]:g}")
    if scale.y is not None:
        notes.append(f"q {scale.y[0]:g}-{scale.y[1]:g}")
    if scale.v is not None:
        notes.append(f"ID/V {scale.v[0]:g}-{scale.v[1]:g}")
    return " [" + ", ".join(notes) + "]" if notes else ""


def make_safe_file_name(text: str) -> str:
    return re.sub(r"[^A-Za-z0-9_.-]+", "_", str(text)).strip("_") or "plot"


def shorten_path(path: str, max_len: int) -> str:
    path = str(path)
    return path if len(path) <= max_len else "..." + path[-max_len + 3:]


def get_sort_parameter_config(sqlite_file: str) -> tuple[int, list[str]]:
    """Read persistent sorting-parameter configuration from SQL.

    Returns (0, []) if it has not been configured yet.
    """
    if not sqlite_file or not os.path.isfile(sqlite_file):
        return 0, []
    initialize_database(sqlite_file)
    conn = sqlite3.connect(sqlite_file)
    cur = conn.cursor()
    cur.execute("SELECT value FROM app_settings WHERE key = 'sort_param_count'")
    row = cur.fetchone()
    if not row:
        conn.close()
        return 0, []
    try:
        count = int(row[0])
    except Exception:
        count = 0
    names = []
    for i in range(1, count + 1):
        cur.execute("SELECT value FROM app_settings WHERE key = ?", (f"sort_param_name_{i}",))
        r = cur.fetchone()
        names.append(str(r[0]) if r and str(r[0]).strip() else f"P{i}")
    conn.close()
    return count, names


def save_sort_parameter_config(sqlite_file: str, count: int, names: list[str]) -> None:
    initialize_database(sqlite_file)
    count = max(1, min(8, int(count)))
    names = [(n.strip() if str(n).strip() else f"P{i + 1}") for i, n in enumerate(names[:count])]
    while len(names) < count:
        names.append(f"P{len(names) + 1}")
    conn = sqlite3.connect(sqlite_file)
    cur = conn.cursor()
    cur.execute("INSERT OR REPLACE INTO app_settings (key, value) VALUES ('sort_param_count', ?)", (str(count),))
    for i, name in enumerate(names, start=1):
        cur.execute("INSERT OR REPLACE INTO app_settings (key, value) VALUES (?, ?)", (f"sort_param_name_{i}", name))
    conn.commit()
    conn.close()


def ask_sort_parameter_config(
    parent: tk.Misc,
    default_count: int = 4,
    default_names: Optional[list[str]] = None,
) -> tuple[int, list[str]]:
    default_names = default_names or [f"P{i}" for i in range(1, default_count + 1)]

    message = (
        "How many sorting parameters do you want to use?"
        "Example: 4 for P1, P2, P3, P4."
    )

    count = simpledialog.askinteger(
        "Sorting parameters",
        message,
        initialvalue=default_count,
        minvalue=1,
        maxvalue=8,
        parent=parent,
    )

    if count is None:
        raise RuntimeError("Sorting parameter setup was cancelled.")

    names: list[str] = []
    for i in range(1, count + 1):
        default = default_names[i - 1] if i - 1 < len(default_names) else f"P{i}"
        name = simpledialog.askstring(
            "Sorting parameter name",
            f"Name of sorting parameter {i}:",
            initialvalue=default,
            parent=parent,
        )
        if name is None:
            raise RuntimeError("Sorting parameter setup was cancelled.")
        names.append(name.strip() or f"P{i}")

    return count, names


def update_experiment_sort_params_in_sql(sqlite_file: str, count: int) -> None:
    """Reparse p1..p8 values from experiment sheet names after count changes."""
    initialize_database(sqlite_file)
    conn = sqlite3.connect(sqlite_file)
    df = pd.read_sql_query("SELECT summary_sheet FROM experiments", conn)
    cur = conn.cursor()
    for _, row in df.iterrows():
        sheet = str(row["summary_sheet"])
        params = parse_sort_params(sheet, count)
        while len(params) < 8:
            params.append("")
        cur.execute(
            """
            UPDATE experiments
            SET p1=?, p2=?, p3=?, p4=?, p5=?, p6=?, p7=?, p8=?
            WHERE summary_sheet=?
            """,
            (*params[:8], sheet),
        )
    conn.commit()
    conn.close()


if __name__ == "__main__":
    app = ExperimentComparisonInterface()
    app.mainloop()
