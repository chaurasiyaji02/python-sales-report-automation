"""Automated Sales Report Builder (Offline Desktop GUI).

Author: Kavya Chaurasia
Repository: https://github.com/chaurasiyaji02/python-sales-report-automation

Builds grouped summary tables and charts from local CSV/Excel files using Tkinter,
Pandas, and Matplotlib. Operates completely offline with no external LLM or cloud APIs.
"""

import os
import re
import sys
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

import matplotlib
import pandas as pd
from matplotlib.figure import Figure

# Respect an explicit headless backend (e.g., Agg during automated tests/exports).
if "matplotlib.backends" not in sys.modules and matplotlib.get_backend().lower() != "agg":
    matplotlib.use("TkAgg")


AGG_MAP = {
    "Sum": "sum",
    "Mean": "mean",
    "Average": "mean",
    "Max": "max",
    "Min": "min",
    "Count": "count",
    "Median": "median",
}

COMMON_ACRONYMS = ("UPI", "COD", "ID", "EMI", "GST", "USA", "UK", "IT", "HR")
_ACRONYM_REGEX = re.compile(
    r"\b(" + "|".join(COMMON_ACRONYMS) + r")\b",
    flags=re.IGNORECASE,
)


def safe_numeric_convert(series: pd.Series) -> pd.Series:
    """Convert numeric or comma-formatted string values safely to numeric, invalid -> NaN."""
    if pd.api.types.is_numeric_dtype(series) and not pd.api.types.is_bool_dtype(series):
        return pd.to_numeric(series, errors="coerce")

    missing_mask = series.isna()
    cleaned = series.astype(str).str.replace(",", "", regex=False).str.strip()
    cleaned = cleaned.where(~missing_mask, other=pd.NA)
    return pd.to_numeric(cleaned, errors="coerce")


def _clean_single_text(text: str) -> str:
    collapsed = re.sub(r"\s+", " ", text.strip())
    titled = collapsed.title()
    return _ACRONYM_REGEX.sub(lambda m: m.group(1).upper(), titled)


def clean_text_series(series: pd.Series, fill_missing: str | None = "Missing") -> pd.Series:
    """Normalize text safely without turning nulls into 'Nan', preserving common acronyms."""
    missing_mask = series.isna()
    non_null = series.loc[~missing_mask].astype(str).map(_clean_single_text)
    empty_mask = non_null == ""

    result = pd.Series(pd.NA, index=series.index, dtype="object")
    result.loc[~missing_mask] = non_null

    final_missing = missing_mask.copy()
    if empty_mask.any():
        final_missing.loc[empty_mask.index] = final_missing.loc[empty_mask.index] | empty_mask

    if fill_missing is not None:
        result.loc[final_missing] = fill_missing
    else:
        result.loc[final_missing] = pd.NA

    return result


def looks_like_date_series(series: pd.Series) -> bool:
    """Detect datetime columns as well as date-like string columns safely."""
    if pd.api.types.is_datetime64_any_dtype(series):
        return True

    if pd.api.types.is_numeric_dtype(series) or pd.api.types.is_bool_dtype(series):
        return False

    non_null = series.dropna()
    if non_null.empty:
        return False

    as_str = non_null.astype(str).str.strip()
    # Require explicit date punctuation so plain numbers or single words are not misclassified.
    has_date_sep = as_str.str.contains(r"[-/]", regex=True)
    if has_date_sep.sum() < max(2, int(0.8 * len(as_str))):
        return False

    parsed = pd.to_datetime(as_str, errors="coerce", format="mixed")
    return int(parsed.notna().sum()) >= max(2, int(0.8 * len(as_str)))


def clean_date_series(
    series: pd.Series,
    date_format: str = "%Y-%m-%d",
    fill_missing: str = "Missing",
) -> pd.Series:
    """Format a datetime or date-like series safely for grouping without altering raw data."""
    if pd.api.types.is_datetime64_any_dtype(series):
        parsed = series
    else:
        parsed = pd.to_datetime(series, errors="coerce", format="mixed")

    formatted = pd.Series(fill_missing, index=series.index, dtype="object")
    valid = parsed.notna()
    formatted.loc[valid] = parsed.loc[valid].dt.strftime(date_format)
    return formatted


def detect_columns(df: pd.DataFrame) -> dict[str, list[str]]:
    """Detect groupable text/date columns and numeric value columns without Pandas4Warning."""
    date_cols: list[str] = []
    text_cols: list[str] = []
    numeric_cols: list[str] = []

    for col in df.columns:
        s = df[col]
        is_num = pd.api.types.is_numeric_dtype(s) and not pd.api.types.is_bool_dtype(s)
        if is_num:
            numeric_cols.append(col)
            continue

        if looks_like_date_series(s):
            date_cols.append(col)
            continue

        is_text = (
            pd.api.types.is_string_dtype(s)
            or pd.api.types.is_object_dtype(s)
            or isinstance(s.dtype, pd.CategoricalDtype)
        )
        if is_text:
            text_cols.append(col)

        converted = safe_numeric_convert(s)
        if int(converted.notna().sum()) >= max(3, int(0.6 * len(df))):
            numeric_cols.append(col)

    group_cols = [c for c in df.columns if c in text_cols or c in date_cols]
    return {
        "group_cols": group_cols,
        "text_cols": text_cols,
        "date_cols": date_cols,
        "numeric_cols": numeric_cols,
    }


def build_grouped_report(
    df: pd.DataFrame,
    group_col: str,
    value_col: str,
    agg_label: str = "Sum",
    deduplicate: bool = True,
    date_cols: set[str] | list[str] | None = None,
    date_format: str = "%Y-%m-%d",
) -> tuple[pd.DataFrame, int, bool]:
    """Clean working copy, optionally drop exact duplicates, and aggregate by group_col."""
    agg_func = AGG_MAP.get(agg_label, "sum")
    df_work = df.copy()

    removed_dups = 0
    if deduplicate:
        before = len(df_work)
        df_work = df_work.drop_duplicates()
        removed_dups = before - len(df_work)

    known_dates = set(date_cols or ())
    is_date = group_col in known_dates or looks_like_date_series(df_work[group_col])

    if is_date:
        df_work[group_col] = clean_date_series(df_work[group_col], date_format=date_format)
    else:
        df_work[group_col] = clean_text_series(df_work[group_col], fill_missing="Missing")

    df_work[value_col] = safe_numeric_convert(df_work[value_col])
    df_work = df_work.dropna(subset=[value_col])

    report = (
        df_work.groupby(group_col, dropna=False)[value_col]
        .agg(agg_func)
        .reset_index()
        .rename(columns={group_col: "Group", value_col: "Value"})
        .sort_values("Value", ascending=False)
        .reset_index(drop=True)
    )
    return report, removed_dups, is_date


def prepare_chart_data(
    report_df: pd.DataFrame,
    chart_type: str,
    top_n: int = 10,
    pie_top_n: int = 6,
    is_date_group: bool = False,
) -> tuple[pd.DataFrame, str]:
    """Validate and slice report data for plotting, grouping Pie remainder into 'Other'."""
    if report_df is None or report_df.empty:
        raise ValueError("Report data is empty.")

    data = report_df.copy()
    data.iloc[:, 1] = pd.to_numeric(data.iloc[:, 1], errors="coerce")
    data = data.dropna(subset=[data.columns[1]]).reset_index(drop=True)
    if data.empty:
        raise ValueError("No numeric values available to plot.")

    total_groups = len(data)
    subtitle = ""

    if chart_type == "Pie":
        values = data.iloc[:, 1].astype(float)
        if (values < 0).any():
            raise ValueError(
                "Pie charts cannot display negative values. Choose Bar, Column, or Line instead."
            )
        if float(values.sum()) <= 0:
            raise ValueError(
                "Pie charts require positive total values (all aggregated values are zero)."
            )

        if total_groups > pie_top_n:
            top_slice = data.head(pie_top_n).copy()
            other_sum = float(data.iloc[pie_top_n:, 1].sum())
            if other_sum > 0:
                other_row = pd.DataFrame(
                    [[ "Other", other_sum ]],
                    columns=[data.columns[0], data.columns[1]],
                )
                data = pd.concat([top_slice, other_row], ignore_index=True)
            else:
                data = top_slice
            subtitle = f"Top {pie_top_n} categories + Other (of {total_groups} groups)"
        return data, subtitle

    if total_groups > top_n:
        data = data.head(top_n).copy()
        subtitle = f"Showing Top {top_n} of {total_groups} groups"

    if chart_type == "Line" and is_date_group:
        # Keep time-series lines ordered chronologically rather than by descending metric value.
        data = data.sort_values(data.columns[0], ascending=True).reset_index(drop=True)

    return data, subtitle


def render_chart_figure(
    plot_df: pd.DataFrame,
    chart_type: str,
    title: str,
    subtitle: str = "",
    figsize: tuple[float, float] = (5.6, 4.4),
    dpi: int = 100,
    group_axis_label: str | None = None,
    value_axis_label: str | None = None,
) -> Figure:
    """Create a Matplotlib Figure for Bar, Column, Line, or Pie chart data."""
    fig = Figure(figsize=figsize, dpi=dpi)
    ax = fig.add_subplot(111)

    labels = plot_df.iloc[:, 0].astype(str).tolist()
    values = plot_df.iloc[:, 1].astype(float).tolist()
    group_label = group_axis_label or str(plot_df.columns[0])
    value_label = value_axis_label or str(plot_df.columns[1])

    if chart_type == "Bar":
        ax.barh(labels[::-1], values[::-1], color="#1E88E5")
        ax.set_xlabel(value_label)
        ax.set_ylabel(group_label)
        ax.grid(axis="x", linestyle="--", alpha=0.35)
    elif chart_type == "Column":
        ax.bar(labels, values, color="#1E88E5")
        ax.set_xlabel(group_label)
        ax.set_ylabel(value_label)
        ax.tick_params(axis="x", rotation=35 if max(len(lbl) for lbl in labels) > 12 else 0)
        ax.grid(axis="y", linestyle="--", alpha=0.35)
    elif chart_type == "Line":
        ax.plot(labels, values, marker="o", linewidth=2, color="#1565C0")
        ax.set_xlabel(group_label)
        ax.set_ylabel(value_label)
        ax.tick_params(axis="x", rotation=35)
        ax.grid(True, linestyle="--", alpha=0.35)
    elif chart_type == "Pie":
        ax.pie(values, labels=labels, autopct="%1.1f%%", startangle=90)
        ax.axis("equal")

    full_title = f"{title}\n({subtitle})" if subtitle else title
    ax.set_title(full_title, fontsize=10.5, pad=10)
    fig.tight_layout()
    return fig


class CorporateReportBuilder:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("Automated Sales Report Builder")
        self.root.geometry("1120x740")
        self.root.resizable(True, True)

        self.file_path = ""
        self.df: pd.DataFrame | None = None
        self.report_df: pd.DataFrame | None = None
        self.date_cols: set[str] = set()
        self.is_date_group = False
        self.canvas = None
        self.current_figure: Figure | None = None

        self.agg_map = dict(AGG_MAP)
        self.date_format_map = {
            "Day (YYYY-MM-DD)": "%Y-%m-%d",
            "Month (YYYY-MM)": "%Y-%m",
        }

        self._build_ui()

    # ---------------- UI ----------------
    def _build_ui(self):
        header = tk.Label(
            self.root,
            text="Automated Sales Report Builder",
            font=("Arial", 18, "bold"),
        )
        header.pack(pady=10)

        # File row
        file_frame = tk.Frame(self.root)
        file_frame.pack(fill="x", padx=15, pady=5)

        tk.Label(file_frame, text="Select CSV/Excel:", font=("Arial", 10)).pack(side="left")
        tk.Button(file_frame, text="Browse", command=self.browse_file, width=10).pack(
            side="left", padx=8
        )
        tk.Button(file_frame, text="Read", command=self.read_file, width=10).pack(side="left")

        self.file_lbl = tk.Label(file_frame, text="No file selected", fg="blue")
        self.file_lbl.pack(side="left", padx=10)

        # Info row
        info_frame = tk.LabelFrame(self.root, text="File Info", padx=10, pady=8)
        info_frame.pack(fill="x", padx=15, pady=6)

        self.info_text = tk.Text(info_frame, height=4)
        self.info_text.pack(fill="x")

        # Controls (dropdowns & options)
        controls = tk.LabelFrame(
            self.root, text="Build Report (GroupBy + Aggregation)", padx=10, pady=10
        )
        controls.pack(fill="x", padx=15, pady=6)

        row1 = tk.Frame(controls)
        row1.pack(fill="x", pady=3)

        tk.Label(row1, text="Group By (Text/Date):").pack(side="left")
        self.group_col_var = tk.StringVar()
        self.group_col_cb = ttk.Combobox(
            row1, textvariable=self.group_col_var, state="disabled", width=24
        )
        self.group_col_cb.pack(side="left", padx=6)

        tk.Label(row1, text="Aggregation:").pack(side="left", padx=(8, 0))
        self.agg_var = tk.StringVar()
        self.agg_cb = ttk.Combobox(
            row1,
            textvariable=self.agg_var,
            state="disabled",
            values=list(self.agg_map.keys()),
            width=13,
        )
        self.agg_cb.pack(side="left", padx=6)

        tk.Label(row1, text="Value (Numeric):").pack(side="left", padx=(8, 0))
        self.value_col_var = tk.StringVar()
        self.value_col_cb = ttk.Combobox(
            row1, textvariable=self.value_col_var, state="disabled", width=22
        )
        self.value_col_cb.pack(side="left", padx=6)

        tk.Label(row1, text="Date Grouping:").pack(side="left", padx=(8, 0))
        self.date_fmt_var = tk.StringVar(value="Day (YYYY-MM-DD)")
        self.date_fmt_cb = ttk.Combobox(
            row1,
            textvariable=self.date_fmt_var,
            state="disabled",
            values=list(self.date_format_map.keys()),
            width=17,
        )
        self.date_fmt_cb.pack(side="left", padx=6)

        row2 = tk.Frame(controls)
        row2.pack(fill="x", pady=8)

        self.dedup_var = tk.BooleanVar(value=True)
        self.dedup_chk = tk.Checkbutton(
            row2,
            text="Remove exact duplicate rows",
            variable=self.dedup_var,
        )
        self.dedup_chk.pack(side="left", padx=(0, 12))

        tk.Button(
            row2,
            text="Preview Report",
            command=self.preview_report,
            width=16,
            bg="#2E7D32",
            fg="white",
        ).pack(side="left", padx=5)

        tk.Label(row2, text="Export as:").pack(side="left", padx=(12, 0))
        self.export_format_var = tk.StringVar(value="Excel (.xlsx)")
        self.export_format_cb = ttk.Combobox(
            row2,
            textvariable=self.export_format_var,
            state="readonly",
            values=["Excel (.xlsx)", "CSV (.csv)"],
            width=14,
        )
        self.export_format_cb.pack(side="left", padx=8)

        tk.Button(row2, text="Export Report", command=self.export_report, width=15).pack(
            side="left", padx=5
        )

        self.status_lbl = tk.Label(controls, text="", fg="#1B5E20", anchor="w")
        self.status_lbl.pack(fill="x", pady=(2, 0))

        # Chart controls
        chart_frame = tk.LabelFrame(self.root, text="Chart Builder", padx=10, pady=8)
        chart_frame.pack(fill="x", padx=15, pady=6)

        c_row = tk.Frame(chart_frame)
        c_row.pack(fill="x", pady=4)

        tk.Label(c_row, text="Chart Type:").pack(side="left")
        self.chart_type_var = tk.StringVar(value="Bar")
        self.chart_type_cb = ttk.Combobox(
            c_row,
            textvariable=self.chart_type_var,
            state="readonly",
            values=["Bar", "Column", "Pie", "Line"],
            width=12,
        )
        self.chart_type_cb.pack(side="left", padx=8)

        tk.Button(
            c_row,
            text="Preview Chart",
            command=self.preview_chart,
            width=15,
            bg="#1565C0",
            fg="white",
        ).pack(side="left", padx=5)
        tk.Button(c_row, text="Export Chart (PNG)", command=self.export_chart, width=18).pack(
            side="left", padx=5
        )

        # Main area: table + chart
        main = tk.Frame(self.root)
        main.pack(fill="both", expand=True, padx=15, pady=8)

        # Table
        table_box = tk.LabelFrame(main, text="Report Preview", padx=8, pady=8)
        table_box.pack(side="left", fill="both", expand=True)

        self.tree = ttk.Treeview(table_box, columns=("A", "B"), show="headings")
        self.tree.heading("A", text="Group")
        self.tree.heading("B", text="Value")
        self.tree.column("A", width=220, anchor="w")
        self.tree.column("B", width=140, anchor="e")

        yscroll = ttk.Scrollbar(table_box, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=yscroll.set)

        self.tree.pack(side="left", fill="both", expand=True)
        yscroll.pack(side="right", fill="y")

        # Chart
        chart_box = tk.LabelFrame(main, text="Chart Preview", padx=8, pady=8)
        chart_box.pack(side="right", fill="both", expand=True)

        self.chart_container = tk.Frame(chart_box)
        self.chart_container.pack(fill="both", expand=True)

    # ---------------- Helpers ----------------
    def _set_info(self, text: str):
        self.info_text.delete("1.0", tk.END)
        if text:
            self.info_text.insert(tk.END, text)

    def _set_status(self, text: str):
        self.status_lbl.config(text=text)

    def _input_folder(self) -> str:
        if not self.file_path:
            return ""
        return os.path.dirname(os.path.abspath(self.file_path))

    def _output_folder(self) -> str:
        input_dir = self._input_folder()
        if not input_dir:
            return ""
        out_dir = os.path.join(input_dir, "outputs")
        os.makedirs(out_dir, exist_ok=True)
        return out_dir

    def _clear_chart(self):
        for widget in self.chart_container.winfo_children():
            widget.destroy()
        self.canvas = None
        self.current_figure = None

    def _clear_table(self):
        for item in self.tree.get_children():
            self.tree.delete(item)
        self.tree.heading("A", text="Group")
        self.tree.heading("B", text="Value")

    def _reset_ui_state(self, clear_df: bool = True):
        if clear_df:
            self.df = None
            self.date_cols = set()
        self.report_df = None
        self.is_date_group = False

        self._clear_table()
        self._clear_chart()
        self._set_info("")
        self._set_status("")

        self.group_col_var.set("")
        self.value_col_var.set("")
        self.agg_var.set("")
        self.group_col_cb.config(state="disabled", values=[])
        self.value_col_cb.config(state="disabled", values=[])
        self.agg_cb.config(state="disabled")
        self.date_fmt_cb.config(state="disabled")

    def _safe_numeric_convert(self, series: pd.Series) -> pd.Series:
        return safe_numeric_convert(series)

    # ---------------- Actions ----------------
    def browse_file(self):
        path = filedialog.askopenfilename(
            title="Select a CSV or Excel file",
            filetypes=[("CSV Files", "*.csv"), ("Excel Files", "*.xlsx *.xls")],
        )
        if path:
            self.file_path = path
            self.file_lbl.config(text=os.path.basename(path))

    def read_file(self):
        self._reset_ui_state(clear_df=True)

        if not self.file_path:
            messagebox.showerror("Error", "Please select a file first.")
            return

        try:
            if self.file_path.lower().endswith(".csv"):
                self.df = pd.read_csv(self.file_path)
            else:
                self.df = pd.read_excel(self.file_path)

            rows, cols = self.df.shape
            headings = list(self.df.columns)
            detected = detect_columns(self.df)
            group_cols = detected["group_cols"]
            numeric_cols = detected["numeric_cols"]
            self.date_cols = set(detected["date_cols"])

            info = (
                f"Rows: {rows} | Columns: {cols}\n"
                f"Detected Date Columns: {', '.join(detected['date_cols']) or 'None'}\n"
                f"Column Headings: " + ", ".join(map(str, headings))
            )
            self._set_info(info)

            self.group_col_cb.config(state="readonly", values=group_cols)
            self.value_col_cb.config(state="readonly", values=numeric_cols)
            self.agg_cb.config(state="readonly")
            self.date_fmt_cb.config(
                state="readonly" if self.date_cols else "disabled"
            )

            self.group_col_var.set(group_cols[0] if group_cols else "")
            self.value_col_var.set(numeric_cols[0] if numeric_cols else "")
            self.agg_var.set("Sum")
            self._set_status(
                f"Loaded {rows} rows and {cols} columns. Ready to preview report."
            )

            messagebox.showinfo(
                "Success",
                "File read successfully. Now select columns and preview report.",
            )

        except Exception as e:
            self._reset_ui_state(clear_df=True)
            messagebox.showerror("Read Error", f"Could not read file.\n\n{e}")

    def preview_report(self):
        if self.df is None:
            messagebox.showerror("Error", "Please Read the file first.")
            return

        group_col = self.group_col_var.get().strip()
        agg_label = self.agg_var.get().strip()
        value_col = self.value_col_var.get().strip()

        if not group_col or not agg_label or not value_col:
            messagebox.showerror(
                "Error", "Please select Group By column, Aggregation, and Value column."
            )
            return

        try:
            date_fmt = self.date_format_map.get(self.date_fmt_var.get(), "%Y-%m-%d")
            report, removed_dups, is_date = build_grouped_report(
                self.df,
                group_col=group_col,
                value_col=value_col,
                agg_label=agg_label,
                deduplicate=bool(self.dedup_var.get()),
                date_cols=self.date_cols,
                date_format=date_fmt,
            )

            self.report_df = report
            self.is_date_group = is_date

            # Clear stale chart whenever report parameters change.
            self._clear_chart()
            self._render_table(report)

            if self.dedup_var.get():
                noun = "row" if removed_dups == 1 else "rows"
                dup_msg = f"Removed {removed_dups} duplicate {noun}"
            else:
                dup_msg = "Duplicate removal disabled"

            self._set_status(
                f"Report ready ({len(report)} groups) — {dup_msg}."
            )

        except Exception as e:
            messagebox.showerror("Report Error", f"Could not build report.\n\n{e}")

    def _render_table(self, report: pd.DataFrame):
        self._clear_table()

        self.tree.heading("A", text=report.columns[0])
        self.tree.heading("B", text=report.columns[1])

        for _, r in report.iterrows():
            a = str(r.iloc[0])
            b = r.iloc[1]
            try:
                b_disp = f"{float(b):,.2f}"
            except Exception:
                b_disp = str(b)
            self.tree.insert("", "end", values=(a, b_disp))

    def export_report(self):
        if self.report_df is None or self.report_df.empty:
            messagebox.showerror("Error", "No report to export. Click 'Preview Report' first.")
            return

        folder = self._output_folder()
        if not folder:
            messagebox.showerror("Error", "Output folder could not be resolved.")
            return

        fmt = self.export_format_var.get()
        base_name = "report_output"

        try:
            if fmt.startswith("Excel"):
                out_path = os.path.join(folder, base_name + ".xlsx")
                self.report_df.to_excel(out_path, index=False)
            else:
                out_path = os.path.join(folder, base_name + ".csv")
                self.report_df.to_csv(out_path, index=False)

            self._set_status(f"Report exported to {out_path}")
            messagebox.showinfo("Exported", f"Report exported successfully:\n{out_path}")
        except Exception as e:
            messagebox.showerror("Export Error", f"Could not export report.\n\n{e}")

    def preview_chart(self):
        if self.report_df is None or self.report_df.empty:
            messagebox.showerror("Error", "No report to chart. Click 'Preview Report' first.")
            return

        from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg

        chart_type = self.chart_type_var.get()
        group_col = self.group_col_var.get().strip() or self.report_df.columns[0]
        value_col = self.value_col_var.get().strip() or self.report_df.columns[1]
        agg_label = self.agg_var.get().strip() or "Value"

        try:
            plot_df, subtitle = prepare_chart_data(
                self.report_df,
                chart_type=chart_type,
                top_n=10,
                pie_top_n=6,
                is_date_group=self.is_date_group,
            )
            title = f"{chart_type} Chart: {agg_label} of {value_col} by {group_col}"
            fig = render_chart_figure(
                plot_df,
                chart_type=chart_type,
                title=title,
                subtitle=subtitle,
                group_axis_label=group_col,
                value_axis_label=f"{agg_label} of {value_col}",
            )

            self._clear_chart()
            self.current_figure = fig
            self.canvas = FigureCanvasTkAgg(fig, master=self.chart_container)
            self.canvas.draw()
            self.canvas.get_tk_widget().pack(fill="both", expand=True)

        except ValueError as warn_err:
            messagebox.showwarning("Chart Warning", str(warn_err))
        except Exception as e:
            messagebox.showerror("Chart Error", f"Could not preview chart.\n\n{e}")

    def export_chart(self):
        if self.current_figure is None:
            messagebox.showerror("Error", "No chart to export. Click 'Preview Chart' first.")
            return

        folder = self._output_folder()
        if not folder:
            messagebox.showerror("Error", "Output folder could not be resolved.")
            return

        out_path = os.path.join(folder, "chart_output.png")
        try:
            self.current_figure.savefig(out_path, dpi=200, bbox_inches="tight")
            self._set_status(f"Chart exported to {out_path}")
            messagebox.showinfo("Exported", f"Chart exported successfully:\n{out_path}")
        except Exception as e:
            messagebox.showerror("Export Error", f"Could not export chart.\n\n{e}")


if __name__ == "__main__":
    root = tk.Tk()
    app = CorporateReportBuilder(root)
    root.mainloop()
