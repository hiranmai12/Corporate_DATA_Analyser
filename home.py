
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import pandas as pd
import matplotlib.pyplot as plt

from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
from matplotlib.backends.backend_tkagg import NavigationToolbar2Tk

import os


class CorporateDataAnalyzer:

    def __init__(self, root):

        self.root = root
        self.root.title("Corporate Data Analysis Tool")
        self.root.geometry("1150x750")
        self.root.minsize(850, 600)

        # Application data
        self.file_path = None
        self.df = None
        self.report_df = None

        self.text_columns = []
        self.numeric_columns = []

        self.group_vars = {}
        self.agg_vars = {}

        self.selected_groups = []
        self.selected_aggs = []

        self.figure = None
        self.canvas = None
        self.toolbar = None

        self.setup_style()
        self.create_scrollable_window()
        self.create_interface()

        self.root.protocol(
            "WM_DELETE_WINDOW",
            self.on_close
        )

    # ==================================================
    # STYLE
    # ==================================================

    def setup_style(self):

        style = ttk.Style()
        style.theme_use("clam")

        style.configure(
            "TButton",
            font=("Arial", 9),
            padding=5
        )

        style.configure(
            "TLabel",
            font=("Arial", 9)
        )

        style.configure(
            "Header.TLabel",
            font=("Arial", 17, "bold"),
            foreground="#163A5F"
        )

        style.configure(
            "TLabelframe.Label",
            font=("Arial", 10, "bold")
        )

        style.configure(
            "TNotebook.Tab",
            padding=(12, 6),
            font=("Arial", 9)
        )

    # ==================================================
    # SCROLLABLE MAIN WINDOW
    # ==================================================

    def create_scrollable_window(self):

        self.main_canvas = tk.Canvas(
            self.root,
            highlightthickness=0
        )

        self.main_scrollbar = ttk.Scrollbar(
            self.root,
            orient="vertical",
            command=self.main_canvas.yview
        )

        self.main_canvas.configure(
            yscrollcommand=self.main_scrollbar.set
        )

        self.main_scrollbar.pack(
            side="right",
            fill="y"
        )

        self.main_canvas.pack(
            side="left",
            fill="both",
            expand=True
        )

        self.main_frame = ttk.Frame(
            self.main_canvas,
            padding=10
        )

        self.canvas_window = self.main_canvas.create_window(
            (0, 0),
            window=self.main_frame,
            anchor="nw"
        )

        self.main_frame.bind(
            "<Configure>",
            self.update_scroll_region
        )

        self.main_canvas.bind(
            "<Configure>",
            self.update_canvas_width
        )

        # Mouse wheel scrolling
        self.main_canvas.bind_all(
            "<MouseWheel>",
            self.mouse_scroll
        )

        self.main_canvas.bind_all(
            "<Button-4>",
            self.mouse_scroll_linux
        )

        self.main_canvas.bind_all(
            "<Button-5>",
            self.mouse_scroll_linux
        )

    def update_scroll_region(self, event=None):

        self.main_canvas.configure(
            scrollregion=self.main_canvas.bbox("all")
        )

    def update_canvas_width(self, event):

        self.main_canvas.itemconfigure(
            self.canvas_window,
            width=event.width
        )

    def mouse_scroll(self, event):

        if event.delta:
            self.main_canvas.yview_scroll(
                int(-event.delta / 120),
                "units"
            )

    def mouse_scroll_linux(self, event):

        if event.num == 4:
            self.main_canvas.yview_scroll(-1, "units")

        elif event.num == 5:
            self.main_canvas.yview_scroll(1, "units")

    # ==================================================
    # MAIN INTERFACE
    # ==================================================

    def create_interface(self):

        # Heading
        ttk.Label(
            self.main_frame,
            text="CORPORATE DATA ANALYSIS TOOL",
            style="Header.TLabel"
        ).pack(pady=(5, 12))

        self.create_file_section()

        self.create_dataset_section()

        self.create_report_section()

        self.create_chart_section()

        self.create_output_section()

        # Status bar
        self.status = tk.StringVar(
            value="Ready | Select a dataset to begin."
        )

        ttk.Label(
            self.main_frame,
            textvariable=self.status,
            relief="sunken",
            anchor="w",
            padding=5
        ).pack(fill="x", pady=5)

    # ==================================================
    # FILE SELECTION
    # ==================================================

    def create_file_section(self):

        frame = ttk.LabelFrame(
            self.main_frame,
            text="1. File Selection",
            padding=8
        )

        frame.pack(fill="x", pady=4)

        self.file_entry = ttk.Entry(frame)

        self.file_entry.pack(
            side="left",
            fill="x",
            expand=True,
            padx=4
        )

        ttk.Button(
            frame,
            text="Browse",
            command=self.browse_file
        ).pack(side="left", padx=3)

        ttk.Button(
            frame,
            text="Read Dataset",
            command=self.read_file
        ).pack(side="left", padx=3)

    def browse_file(self):

        path = filedialog.askopenfilename(
            filetypes=[
                ("Supported Files", "*.csv *.xlsx *.xls"),
                ("CSV Files", "*.csv"),
                ("Excel Files", "*.xlsx *.xls")
            ]
        )

        if path:

            self.file_path = path

            self.file_entry.delete(0, tk.END)
            self.file_entry.insert(0, path)

            self.reset_data()

            self.status.set(
                "File selected. Click Read Dataset."
            )

    # ==================================================
    # DATASET INFORMATION
    # ==================================================

    def create_dataset_section(self):

        frame = ttk.LabelFrame(
            self.main_frame,
            text="2. Dataset Information",
            padding=8
        )

        frame.pack(fill="x", pady=4)

        self.row_label = ttk.Label(
            frame,
            text="Total Rows: 0"
        )

        self.row_label.pack(anchor="w", padx=5, pady=2)

        self.col_label = ttk.Label(
            frame,
            text="Total Columns: 0"
        )

        self.col_label.pack(anchor="w", padx=5, pady=2)

        self.heading_label = ttk.Label(
            frame,
            text="Column Headings: Not Loaded",
            wraplength=1050
        )

        self.heading_label.pack(
            anchor="w",
            padx=5,
            pady=3
        )

        self.detect_label = ttk.Label(
            frame,
            text="Detected Text Columns: None\n"
                 "Detected Numeric Columns: None",
            wraplength=1050
        )

        self.detect_label.pack(
            anchor="w",
            padx=5,
            pady=3
        )

    # ==================================================
    # READ DATASET
    # ==================================================

    def read_file(self):

        if not self.file_path:

            messagebox.showerror(
                "File Error",
                "Please select a file first."
            )

            return

        try:

            extension = os.path.splitext(
                self.file_path
            )[1].lower()

            if extension == ".csv":

                self.df = pd.read_csv(
                    self.file_path,
                    low_memory=False
                )

            elif extension in [".xlsx", ".xls"]:

                self.df = pd.read_excel(
                    self.file_path
                )

            else:

                raise ValueError(
                    "Unsupported file format."
                )

            if self.df.empty:

                raise ValueError(
                    "The selected dataset is empty."
                )

            # Clean column headings
            self.df.columns = [
                str(col).strip()
                for col in self.df.columns
            ]

            if self.df.columns.duplicated().any():

                raise ValueError(
                    "Duplicate column headings found."
                )

            # Clear old report and chart
            self.clear_outputs()

            self.detect_columns()

            self.row_label.config(
                text=f"Total Rows: {len(self.df):,}"
            )

            self.col_label.config(
                text=f"Total Columns: {len(self.df.columns)}"
            )

            self.heading_label.config(
                text="Column Headings: " +
                ", ".join(self.df.columns)
            )

            self.detect_label.config(
                text=
                "Detected Text Columns: " +
                ", ".join(self.text_columns) +
                "\nDetected Numeric Columns: " +
                ", ".join(self.numeric_columns)
            )

            self.create_selection_checkboxes()

            self.status.set(
                "Dataset loaded successfully."
            )

            messagebox.showinfo(
                "Success",
                "Dataset loaded successfully!"
            )

        except Exception as e:

            self.df = None

            messagebox.showerror(
                "Reading Error",
                str(e)
            )

    # ==================================================
    # AUTOMATIC COLUMN DETECTION
    # ==================================================

    def detect_columns(self):

        self.text_columns = []
        self.numeric_columns = []

        for col in self.df.columns:

            series = self.df[col]

            if pd.api.types.is_numeric_dtype(series):

                self.numeric_columns.append(col)

            elif (
                pd.api.types.is_object_dtype(series)
                or pd.api.types.is_string_dtype(series)
            ):

                cleaned = (
                    series.astype("string")
                    .str.replace(",", "", regex=False)
                    .str.strip()
                )

                converted = pd.to_numeric(
                    cleaned,
                    errors="coerce"
                )

                valid_count = series.notna().sum()

                if (
                    valid_count > 0
                    and converted.notna().sum() == valid_count
                ):

                    self.numeric_columns.append(col)

                    self.df[col] = converted

                else:

                    self.text_columns.append(col)

            else:

                self.text_columns.append(col)

    # ==================================================
    # REPORT BUILDER
    # ==================================================

    def create_report_section(self):

        frame = ttk.LabelFrame(
            self.main_frame,
            text="3. Interactive Report Builder",
            padding=8
        )

        frame.pack(fill="x", pady=4)

        # Group By section
        group_frame = ttk.LabelFrame(
            frame,
            text="Group By Columns (Select Multiple)",
            padding=6
        )

        group_frame.pack(
            side="left",
            fill="both",
            expand=True,
            padx=4
        )

        self.group_checkbox_frame = ttk.Frame(
            group_frame
        )

        self.group_checkbox_frame.pack(
            fill="both",
            expand=True
        )

        # Aggregation section
        agg_frame = ttk.LabelFrame(
            frame,
            text="Aggregation Methods (Select Multiple)",
            padding=6
        )

        agg_frame.pack(
            side="left",
            fill="both",
            expand=True,
            padx=4
        )

        self.agg_checkbox_frame = ttk.Frame(
            agg_frame
        )

        self.agg_checkbox_frame.pack(
            fill="both",
            expand=True
        )

        # Value column
        value_frame = ttk.LabelFrame(
            frame,
            text="Value Column",
            padding=6
        )

        value_frame.pack(
            side="left",
            fill="y",
            padx=4
        )

        self.value_combo = ttk.Combobox(
            value_frame,
            state="readonly",
            width=18
        )

        self.value_combo.pack(
            padx=4,
            pady=8
        )

        # Preview and export buttons
        button_frame = ttk.Frame(frame)

        button_frame.pack(
            side="left",
            padx=6
        )

        ttk.Button(
            button_frame,
            text="Preview Report",
            command=self.generate_report
        ).pack(
            pady=4,
            fill="x"
        )

        ttk.Button(
            button_frame,
            text="Export Report",
            command=self.export_report
        ).pack(
            pady=4,
            fill="x"
        )

    # ==================================================
    # CREATE CHECKBOXES DYNAMICALLY
    # ==================================================

    def create_selection_checkboxes(self):

        # Clear previous checkboxes
        for widget in self.group_checkbox_frame.winfo_children():
            widget.destroy()

        for widget in self.agg_checkbox_frame.winfo_children():
            widget.destroy()

        self.group_vars = {}
        self.agg_vars = {}

        # GROUP BY CHECKBOXES
        for index, col in enumerate(self.text_columns):

            var = tk.BooleanVar(value=False)

            self.group_vars[col] = var

            ttk.Checkbutton(
                self.group_checkbox_frame,
                text=col,
                variable=var
            ).grid(
                row=index,
                column=0,
                sticky="w",
                padx=4,
                pady=2
            )

        if not self.text_columns:

            ttk.Label(
                self.group_checkbox_frame,
                text="No text columns available."
            ).pack(anchor="w")

        # AGGREGATION CHECKBOXES
        self.aggregation_methods = [
            "sum",
            "mean",
            "average",
            "max",
            "min",
            "count",
            "median"
        ]

        for index, method in enumerate(
            self.aggregation_methods
        ):

            var = tk.BooleanVar(value=False)

            self.agg_vars[method] = var

            ttk.Checkbutton(
                self.agg_checkbox_frame,
                text=method.upper(),
                variable=var
            ).grid(
                row=index,
                column=0,
                sticky="w",
                padx=4,
                pady=2
            )

        # VALUE COLUMN DROPDOWN
        self.value_combo["values"] = self.numeric_columns

        if self.numeric_columns:

            self.value_combo.current(0)

        else:

            self.value_combo.set("")

    # ==================================================
    # GENERATE REPORT
    # ==================================================

    def generate_report(self):

        try:

            if self.df is None:

                raise ValueError(
                    "Please read the dataset first."
                )

            # Get checked Group By columns
            self.selected_groups = [
                col
                for col, var in self.group_vars.items()
                if var.get()
            ]

            if not self.selected_groups:

                raise ValueError(
                    "Please select at least one Group By column."
                )

            # Get checked aggregation methods
            self.selected_aggs = [
                method
                for method, var in self.agg_vars.items()
                if var.get()
            ]

            if not self.selected_aggs:

                raise ValueError(
                    "Please select at least one aggregation method."
                )

            # Get value column
            value_col = self.value_combo.get()

            if not value_col:

                raise ValueError(
                    "Please select a Value Column."
                )

            # Convert average to mean
            methods = [
                "mean" if method == "average" else method
                for method in self.selected_aggs
            ]

            # Group and aggregate
            grouped = (
                self.df.groupby(
                    self.selected_groups,
                    dropna=False
                )[value_col]
                .agg(methods)
            )

            # Create clean output column names
            if isinstance(grouped, pd.Series):

                grouped = grouped.to_frame(
                    name=f"{value_col}_{methods[0]}"
                )

            else:

                grouped.columns = [
                    f"{value_col}_{method}"
                    for method in methods
                ]

            result = grouped.reset_index()

            # Automatically sort descending by
            # the first selected aggregation.
            sort_column = f"{value_col}_{methods[0]}"

            result = result.sort_values(
                by=sort_column,
                ascending=False,
                na_position="last"
            )

            self.report_df = result.reset_index(
                drop=True
            )

            # Clear old chart
            self.clear_chart()

            # Display result
            self.display_report()

            self.status.set(
                "Report generated successfully."
            )

        except Exception as e:

            messagebox.showerror(
                "Report Error",
                str(e)
            )

    # ==================================================
    # DISPLAY REPORT TABLE
    # ==================================================

    def display_report(self):

        for widget in self.table_frame.winfo_children():
            widget.destroy()

        columns = list(self.report_df.columns)

        tree = ttk.Treeview(
            self.table_frame,
            columns=columns,
            show="headings",
            height=12
        )

        for col in columns:

            tree.heading(
                col,
                text=col
            )

            tree.column(
                col,
                width=145,
                minwidth=100,
                anchor="center"
            )

        for _, row in self.report_df.iterrows():

            values = [
                "" if pd.isna(value) else value
                for value in row
            ]

            tree.insert(
                "",
                "end",
                values=values
            )

        # Scrollbars
        y_scroll = ttk.Scrollbar(
            self.table_frame,
            orient="vertical",
            command=tree.yview
        )

        x_scroll = ttk.Scrollbar(
            self.table_frame,
            orient="horizontal",
            command=tree.xview
        )

        tree.configure(
            yscrollcommand=y_scroll.set,
            xscrollcommand=x_scroll.set
        )

        tree.grid(
            row=0,
            column=0,
            sticky="nsew"
        )

        y_scroll.grid(
            row=0,
            column=1,
            sticky="ns"
        )

        x_scroll.grid(
            row=1,
            column=0,
            sticky="ew"
        )

        self.table_frame.grid_rowconfigure(
            0,
            weight=1
        )

        self.table_frame.grid_columnconfigure(
            0,
            weight=1
        )

    # ==================================================
    # EXPORT REPORT
    # ==================================================

    def export_report(self):

        if self.report_df is None:

            messagebox.showerror(
                "Export Error",
                "Please generate a report first."
            )

            return

        try:

            folder = os.path.dirname(
                self.file_path
            )

            base_name = os.path.splitext(
                os.path.basename(self.file_path)
            )[0]

            path = filedialog.asksaveasfilename(
                initialdir=folder,
                initialfile=base_name + "_report.xlsx",
                defaultextension=".xlsx",
                filetypes=[
                    ("Excel Files", "*.xlsx"),
                    ("CSV Files", "*.csv")
                ]
            )

            if not path:
                return

            extension = os.path.splitext(path)[1].lower()

            if extension == ".xlsx":

                self.report_df.to_excel(
                    path,
                    index=False
                )

            elif extension == ".csv":

                self.report_df.to_csv(
                    path,
                    index=False
                )

            else:

                raise ValueError(
                    "Unsupported export format."
                )

            messagebox.showinfo(
                "Success",
                f"Report exported successfully:\n{path}"
            )

        except Exception as e:

            messagebox.showerror(
                "Export Error",
                str(e)
            )

    # ==================================================
    # CHART BUILDER
    # ==================================================

    def create_chart_section(self):

        frame = ttk.LabelFrame(
            self.main_frame,
            text="4. Chart Builder",
            padding=8
        )

        frame.pack(fill="x", pady=4)

        ttk.Label(
            frame,
            text="Chart Type:"
        ).pack(side="left", padx=5)

        self.chart_combo = ttk.Combobox(
            frame,
            values=[
                "Bar Chart",
                "Column Chart",
                "Line Chart",
                "Pie Chart"
            ],
            state="readonly",
            width=18
        )

        self.chart_combo.pack(
            side="left",
            padx=5
        )

        self.chart_combo.current(0)

        ttk.Button(
            frame,
            text="Preview Chart",
            command=self.generate_chart
        ).pack(side="left", padx=8)

        ttk.Button(
            frame,
            text="Export Chart",
            command=self.export_chart
        ).pack(side="left", padx=5)

    # ==================================================
    # OUTPUT SECTION
    # ==================================================

    def create_output_section(self):

        notebook = ttk.Notebook(
            self.main_frame
        )

        notebook.pack(
            fill="both",
            expand=True,
            pady=5
        )

        # Report preview
        report_tab = ttk.Frame(notebook)

        notebook.add(
            report_tab,
            text="Report Preview"
        )

        self.table_frame = ttk.Frame(
            report_tab,
            height=300
        )

        self.table_frame.pack(
            fill="both",
            expand=True
        )

        self.table_frame.pack_propagate(False)

        # Chart preview
        chart_tab = ttk.Frame(notebook)

        notebook.add(
            chart_tab,
            text="Chart Preview"
        )

        self.chart_frame = ttk.Frame(
            chart_tab,
            height=380
        )

        self.chart_frame.pack(
            fill="both",
            expand=True
        )

        self.chart_frame.pack_propagate(False)

        self.notebook = notebook

    # ==================================================
    # GENERATE CHART
    # ==================================================

    def generate_chart(self):

        if self.df is None:

            messagebox.showerror(
                "Chart Error",
                "Please read the dataset first."
            )

            return

        if self.report_df is None:

            messagebox.showerror(
                "Chart Error",
                "Please generate a report first."
            )

            return

        try:

            chart_type = self.chart_combo.get()

            if not chart_type:

                raise ValueError(
                    "Please select a chart type."
                )

            self.clear_chart()

            # Use the first selected Group By column
            x_col = self.selected_groups[0]

            # Use the first numeric report column
            value_cols = [
                col for col in self.report_df.columns
                if col not in self.selected_groups
                and pd.api.types.is_numeric_dtype(
                    self.report_df[col]
                )
            ]

            if not value_cols:

                raise ValueError(
                    "No numeric aggregation columns found."
                )

            y_col = value_cols[0]

            plot_data = self.report_df.copy()

            # Limit categories for readable charts
            if chart_type == "Pie Chart":

                plot_data = plot_data.head(10)

            self.figure, ax = plt.subplots(
                figsize=(9, 5),
                dpi=100
            )

            x_values = plot_data[x_col].astype(str)
            y_values = plot_data[y_col]

            if chart_type == "Bar Chart":

                ax.barh(
                    x_values,
                    y_values
                )

                ax.invert_yaxis()

            elif chart_type == "Column Chart":

                ax.bar(
                    x_values,
                    y_values
                )

                ax.tick_params(
                    axis="x",
                    rotation=45
                )

            elif chart_type == "Line Chart":

                ax.plot(
                    x_values,
                    y_values,
                    marker="o"
                )

                ax.tick_params(
                    axis="x",
                    rotation=45
                )

            elif chart_type == "Pie Chart":

                if (y_values < 0).any():

                    raise ValueError(
                        "Pie chart cannot display negative values."
                    )

                if y_values.sum() <= 0:

                    raise ValueError(
                        "Pie chart requires a positive total."
                    )

                ax.pie(
                    y_values,
                    labels=x_values,
                    autopct="%1.1f%%",
                    startangle=90
                )

            if chart_type != "Pie Chart":

                ax.set_xlabel(x_col)
                ax.set_ylabel(y_col)

                ax.set_title(
                    f"{chart_type}: {y_col} by {x_col}"
                )

                ax.grid(
                    axis="y",
                    alpha=0.3
                )

            else:

                ax.set_title(
                    f"{chart_type}: {y_col} by {x_col}"
                )

            self.figure.tight_layout()

            # Display inside Tkinter
            self.canvas = FigureCanvasTkAgg(
                self.figure,
                master=self.chart_frame
            )

            self.canvas.draw()

            self.canvas.get_tk_widget().pack(
                fill="both",
                expand=True
            )

            # Navigation toolbar
            self.toolbar = NavigationToolbar2Tk(
                self.canvas,
                self.chart_frame,
                pack_toolbar=False
            )

            self.toolbar.update()

            self.toolbar.pack(
                side="bottom",
                fill="x"
            )

            self.notebook.select(1)

            self.status.set(
                "Chart generated successfully."
            )

            # Scroll to output section
            self.root.update_idletasks()

            self.main_canvas.yview_moveto(1.0)

        except Exception as e:

            self.clear_chart()

            messagebox.showerror(
                "Chart Error",
                str(e)
            )

    # ==================================================
    # EXPORT CHART
    # ==================================================

    def export_chart(self):

        if self.figure is None:

            messagebox.showerror(
                "Export Error",
                "Please generate a chart first."
            )

            return

        try:

            folder = os.path.dirname(
                self.file_path
            )

            base_name = os.path.splitext(
                os.path.basename(self.file_path)
            )[0]

            path = filedialog.asksaveasfilename(
                initialdir=folder,
                initialfile=base_name + "_chart.png",
                defaultextension=".png",
                filetypes=[
                    ("PNG Image", "*.png")
                ]
            )

            if not path:
                return

            self.figure.savefig(
                path,
                dpi=300,
                bbox_inches="tight"
            )

            messagebox.showinfo(
                "Success",
                f"Chart exported successfully:\n{path}"
            )

        except Exception as e:

            messagebox.showerror(
                "Export Error",
                str(e)
            )

    # ==================================================
    # CLEAR CHART
    # ==================================================

    def clear_chart(self):

        if self.canvas:

            self.canvas.get_tk_widget().destroy()
            self.canvas = None

        if self.toolbar:

            self.toolbar.destroy()
            self.toolbar = None

        if self.figure:

            plt.close(self.figure)
            self.figure = None

    # ==================================================
    # CLEAR OUTPUTS
    # ==================================================

    def clear_outputs(self):

        self.report_df = None

        self.clear_chart()

        if hasattr(self, "table_frame"):

            for widget in self.table_frame.winfo_children():
                widget.destroy()

    # ==================================================
    # RESET APPLICATION DATA
    # ==================================================

    def reset_data(self):

        self.df = None

        self.text_columns = []
        self.numeric_columns = []

        self.row_label.config(
            text="Total Rows: 0"
        )

        self.col_label.config(
            text="Total Columns: 0"
        )

        self.heading_label.config(
            text="Column Headings: Not Loaded"
        )

        self.detect_label.config(
            text="Detected Text Columns: None\n"
                 "Detected Numeric Columns: None"
        )

        self.clear_outputs()

        self.group_vars = {}
        self.agg_vars = {}

        for widget in self.group_checkbox_frame.winfo_children():
            widget.destroy()

        for widget in self.agg_checkbox_frame.winfo_children():
            widget.destroy()

        self.value_combo.set("")
        self.value_combo["values"] = []

    # ==================================================
    # CLOSE APPLICATION
    # ==================================================

    def on_close(self):

        self.clear_chart()

        plt.close("all")

        self.root.destroy()


# ======================================================
# RUN APPLICATION
# ======================================================

if __name__ == "__main__":

    root = tk.Tk()

    app = CorporateDataAnalyzer(root)

    root.mainloop()
