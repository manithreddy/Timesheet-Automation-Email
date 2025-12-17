import importlib
import os
from collections import deque
from pathlib import Path
import subprocess
import sys
import threading
from typing import Dict, List, Optional, Tuple

import pandas as pd
import tkinter as tk
import tkinter.font as tkfont
from tkinter import filedialog, messagebox, ttk
import webbrowser


MAX_LOG_LINES = 400
TOKEN_HELP_LINKS = {
    "BOX": (
        "Open Box developer console",
        "https://app.box.com/developers/console/app/2484220/configuration",
    ),
    "DROPBOX": (
        "Open Dropbox app settings",
        "https://www.dropbox.com/developers/apps/info/3bxvr56my7k3rgw#settings",
    ),
}


class TimesheetApp(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title("Timesheet Automation Desktop App")
        self.minsize(1100, 750)

        self.token_help_url: str = ""
        self.report_df = pd.DataFrame()
        self.filtered_df = pd.DataFrame()
        self.sort_state: Dict[str, bool] = {}
        self.pipeline_module = None
        self.pipeline_thread: Optional[threading.Thread] = None
        self.columns_sized = False

        self.setup_style()
        self.setup_variables()
        self.create_layout()
        self._set_status("Idle", "#1d4ed8")

        self.load_report()
        self.update_filter_options()
        self.refresh_report_table()
        self.load_log_tail()
        self.after(5000, self.schedule_log_refresh)

    # ------------------------------------------------------------------ UI setup
    def setup_style(self) -> None:
        style = ttk.Style(self)
        preferred_theme = "clam"
        if preferred_theme in style.theme_names():
            style.theme_use(preferred_theme)
        style.configure("TFrame", padding=5)
        style.configure("TLabelFrame", padding=10)
        style.configure("TButton", padding=(10, 6))
        style.configure("Treeview", rowheight=24)
        style.configure("Status.TLabel", foreground="#1d4ed8")

    def setup_variables(self) -> None:
        self.imap_server_var = tk.StringVar(value=os.getenv("TS_IMAP_SERVER", "imap.gmail.com"))
        self.email_user_var = tk.StringVar(value=os.getenv("TS_EMAIL_USER", ""))
        self.email_pass_var = tk.StringVar(value=os.getenv("TS_EMAIL_PASS", ""))
        self.days_back_var = tk.StringVar(value=os.getenv("TS_DAYS_BACK", "7"))
        self.storage_provider_var = tk.StringVar(value=os.getenv("TS_STORAGE_PROVIDER", "BOX"))
        self.provider_tokens: Dict[str, tk.StringVar] = {
            "BOX": tk.StringVar(value=os.getenv("BOX_DEVELOPER_TOKEN", "")),
            "DROPBOX": tk.StringVar(value=os.getenv("DROPBOX_ACCESS_TOKEN", "")),
        }
        self.status_message_var = tk.StringVar(value="Idle")

        self.search_var = tk.StringVar()
        self.start_date_var = tk.StringVar()
        self.end_date_var = tk.StringVar()
        self.filter_comboboxes: Dict[str, ttk.Combobox] = {}

    def create_layout(self) -> None:
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(0, weight=0)
        self.grid_rowconfigure(1, weight=3)
        self.grid_rowconfigure(2, weight=2)

        top_frame = ttk.Frame(self)
        top_frame.grid(row=0, column=0, sticky="ew", padx=10, pady=(10, 5))
        self.build_top_section(top_frame)

        middle_pane = ttk.PanedWindow(self, orient="horizontal")
        middle_pane.grid(row=1, column=0, sticky="nsew", padx=10)
        self.middle_pane = middle_pane

        filters_frame = ttk.LabelFrame(middle_pane, text="Filters", padding=10)
        filters_frame.grid_columnconfigure(1, weight=1)
        results_frame = ttk.Frame(middle_pane)
        results_frame.grid_rowconfigure(0, weight=1)
        results_frame.grid_columnconfigure(0, weight=1)

        middle_pane.add(filters_frame)
        middle_pane.add(results_frame)

        self.build_middle_section(filters_frame, results_frame)

        log_frame = ttk.LabelFrame(self, text="Pipeline Log", padding=10)
        log_frame.grid(row=2, column=0, sticky="nsew", padx=10, pady=(5, 10))
        self.build_log_section(log_frame)

        self.after(0, lambda: self._ensure_initial_sash(middle_pane, 260))
        middle_pane.bind("<Configure>", lambda _event: self._enforce_min_sash(middle_pane, 260))

    def build_top_section(self, parent: ttk.Frame) -> None:
        parent.grid_columnconfigure(0, weight=1)
        parent.grid_columnconfigure(1, weight=1)
        parent.grid_columnconfigure(2, weight=1)

        connection_frame = ttk.LabelFrame(parent, text="Connection", padding=10)
        storage_frame = ttk.LabelFrame(parent, text="Storage", padding=10)
        run_frame = ttk.LabelFrame(parent, text="Run", padding=10)

        connection_frame.grid(row=0, column=0, sticky="nsew", padx=(0, 10))
        storage_frame.grid(row=0, column=1, sticky="nsew", padx=10)
        run_frame.grid(row=0, column=2, sticky="nsew", padx=(10, 0))

        labels = [
            ("IMAP Server", self.imap_server_var),
            ("Email User", self.email_user_var),
            ("Email Password", self.email_pass_var),
            ("Days Back", self.days_back_var),
        ]
        connection_frame.grid_columnconfigure(1, weight=1)
        for row, (label_text, var) in enumerate(labels):
            ttk.Label(connection_frame, text=f"{label_text}:").grid(row=row, column=0, sticky="w", pady=4)
            show = "*" if label_text == "Email Password" else None
            entry = ttk.Entry(connection_frame, textvariable=var, show=show)
            entry.grid(row=row, column=1, sticky="ew", pady=4)

        storage_frame.grid_columnconfigure(1, weight=1)
        provider_row = ttk.Frame(storage_frame)
        provider_row.grid(row=0, column=0, columnspan=2, sticky="w")
        ttk.Radiobutton(
            provider_row,
            text="Box",
            value="BOX",
            variable=self.storage_provider_var,
            command=self.on_provider_change,
        ).pack(side="left", padx=(0, 12))
        ttk.Radiobutton(
            provider_row,
            text="Dropbox",
            value="DROPBOX",
            variable=self.storage_provider_var,
            command=self.on_provider_change,
        ).pack(side="left")

        self.token_label = ttk.Label(storage_frame, text="")
        self.token_label.grid(row=1, column=0, sticky="w", pady=(10, 0))
        self.token_entry = ttk.Entry(storage_frame, show="*")
        self.token_entry.grid(row=1, column=1, sticky="ew", pady=(10, 0))

        self.token_help_button = ttk.Button(storage_frame, text="", command=self.open_token_help)
        self.token_help_button.grid(row=2, column=0, sticky="w", pady=(8, 0))

        run_frame.grid_columnconfigure(0, weight=1)
        self.run_button = ttk.Button(run_frame, text="Run Pipeline", command=self.run_pipeline)
        self.run_button.grid(row=0, column=0, sticky="ew", pady=(0, 10))
        self.status_label = ttk.Label(run_frame, textvariable=self.status_message_var, style="Status.TLabel")
        self.status_label.grid(row=1, column=0, sticky="w")

        self.on_provider_change()

    def build_middle_section(self, filters_frame: ttk.LabelFrame, results_frame: ttk.Frame) -> None:
        filters_frame.grid_columnconfigure(1, weight=1)

        ttk.Label(filters_frame, text="Search:").grid(row=0, column=0, sticky="w", pady=4)
        ttk.Entry(filters_frame, textvariable=self.search_var).grid(row=0, column=1, sticky="ew", pady=4)
        self.search_var.trace_add("write", lambda *_: self.refresh_report_table())

        filter_specs = [
            ("Status", "status"),
            ("Employee Name", "employee_name"),
            ("File Type", "file_type"),
            ("Reason for Rejection", "reason_for_rejection"),
        ]
        self.filter_comboboxes = {}
        for idx, (label_text, key) in enumerate(filter_specs, start=1):
            ttk.Label(filters_frame, text=f"{label_text}:").grid(row=idx, column=0, sticky="w", pady=4)
            combo = ttk.Combobox(filters_frame, state="readonly", values=["All"])
            combo.set("All")
            combo.grid(row=idx, column=1, sticky="ew", pady=4)
            combo.bind("<<ComboboxSelected>>", lambda _event: self.refresh_report_table())
            self.filter_comboboxes[key] = combo

        ttk.Label(filters_frame, text="Start Date (YYYY-MM-DD):").grid(row=5, column=0, sticky="w", pady=4)
        ttk.Entry(filters_frame, textvariable=self.start_date_var).grid(row=5, column=1, sticky="ew", pady=4)
        ttk.Label(filters_frame, text="End Date (YYYY-MM-DD):").grid(row=6, column=0, sticky="w", pady=4)
        ttk.Entry(filters_frame, textvariable=self.end_date_var).grid(row=6, column=1, sticky="ew", pady=4)

        self.start_date_var.trace_add("write", lambda *_: self.refresh_report_table())
        self.end_date_var.trace_add("write", lambda *_: self.refresh_report_table())

        ttk.Button(filters_frame, text="Clear Filters", command=self.clear_filters).grid(
            row=7, column=0, columnspan=2, sticky="ew", pady=(10, 0)
        )

        results_frame.grid_rowconfigure(0, weight=1)
        results_frame.grid_columnconfigure(0, weight=1)

        table_frame = ttk.LabelFrame(results_frame, text="Results", padding=10)
        table_frame.grid(row=0, column=0, sticky="nsew")
        table_frame.grid_columnconfigure(0, weight=1)
        table_frame.grid_rowconfigure(0, weight=1)

        self.columns = [
            "timestamp",
            "filename",
            "employee_name",
            "file_type",
            "status",
            "validation_message",
            "destination",
            "reason_for_rejection",
            "email_sender",
        ]
        self.sort_state = {col: False for col in self.columns}

        self.tree = ttk.Treeview(table_frame, columns=self.columns, show="headings", selectmode="browse")
        for col in self.columns:
            self.tree.heading(col, text=col, command=lambda c=col: self.sort_by_column(c))
            self.tree.column(col, width=140, anchor="w")
        tree_scroll_y = ttk.Scrollbar(table_frame, orient="vertical", command=self.tree.yview)
        tree_scroll_x = ttk.Scrollbar(table_frame, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=tree_scroll_y.set, xscrollcommand=tree_scroll_x.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        tree_scroll_y.grid(row=0, column=1, sticky="ns")
        tree_scroll_x.grid(row=1, column=0, sticky="ew")
        self.tree.bind("<Double-1>", self.on_tree_double_click)

        button_row = ttk.Frame(table_frame)
        button_row.grid(row=2, column=0, columnspan=2, sticky="e", pady=(10, 0))
        ttk.Button(button_row, text="Export CSV", command=self.export_csv).pack(side="left", padx=(0, 10))
        ttk.Button(button_row, text="Export Excel", command=self.export_excel).pack(side="left")

    def build_log_section(self, parent: ttk.LabelFrame) -> None:
        parent.grid_columnconfigure(0, weight=1)
        parent.grid_rowconfigure(0, weight=1)

        self.log_text = tk.Text(parent, wrap="none", state="disabled", font=("Consolas", 10))
        log_scroll_y = ttk.Scrollbar(parent, orient="vertical", command=self.log_text.yview)
        log_scroll_x = ttk.Scrollbar(parent, orient="horizontal", command=self.log_text.xview)
        self.log_text.configure(yscrollcommand=log_scroll_y.set, xscrollcommand=log_scroll_x.set)
        self.log_text.grid(row=0, column=0, sticky="nsew")
        log_scroll_y.grid(row=0, column=1, sticky="ns")
        log_scroll_x.grid(row=1, column=0, sticky="ew")

    # ------------------------------------------------------------------ Callbacks
    def on_provider_change(self) -> None:
        provider = self.storage_provider_var.get().strip().upper() or "BOX"
        if provider not in {"BOX", "DROPBOX"}:
            provider = "BOX"
            self.storage_provider_var.set(provider)

        label_text = "Box Developer Token" if provider == "BOX" else "Dropbox Access Token"
        self.token_label.config(text=f"{label_text}:")
        self.token_entry.configure(textvariable=self.provider_tokens[provider])
        self.token_entry.state(["!disabled"])

        link_text, link_url = TOKEN_HELP_LINKS.get(provider, ("", ""))
        self.token_help_url = link_url
        if link_text:
            self.token_help_button.config(text=link_text)
            self.token_help_button.state(["!disabled"])
        else:
            self.token_help_button.config(text="")
            self.token_help_button.state(["disabled"])

    def get_storage_config(self) -> Dict[str, str]:
        provider = self.storage_provider_var.get().strip().upper() or "BOX"
        if provider not in {"BOX", "DROPBOX"}:
            provider = "BOX"
        token_value = self.provider_tokens[provider].get().strip()
        return {"provider": provider, "token": token_value}

    def run_pipeline(self) -> None:
        if self.pipeline_thread and self.pipeline_thread.is_alive():
            return

        config = self.get_storage_config()
        run_params = {
            "imap": self.imap_server_var.get().strip(),
            "user": self.email_user_var.get().strip(),
            "password": self.email_pass_var.get(),
            "days_back": self.days_back_var.get().strip() or "7",
        }

        self.run_button.state(["disabled"])
        self._set_status("Running...", "#1d4ed8")

        self.pipeline_thread = threading.Thread(
            target=self._run_pipeline_worker,
            args=(config, run_params),
            daemon=True,
        )
        self.pipeline_thread.start()

    def _run_pipeline_worker(self, config: Dict[str, str], params: Dict[str, str]) -> None:
        success = True
        error_message: Optional[str] = None
        try:
            os.environ["TS_IMAP_SERVER"] = params["imap"]
            os.environ["TS_EMAIL_USER"] = params["user"]
            os.environ["TS_EMAIL_PASS"] = params["password"]
            os.environ["TS_STORAGE_PROVIDER"] = config["provider"]
            days_back_value = params["days_back"] if params["days_back"].isdigit() else "7"
            os.environ["TS_DAYS_BACK"] = days_back_value
            if config["provider"] == "BOX":
                os.environ["BOX_DEVELOPER_TOKEN"] = config["token"]
                os.environ["DROPBOX_ACCESS_TOKEN"] = ""
            else:
                os.environ["DROPBOX_ACCESS_TOKEN"] = config["token"]
                os.environ["BOX_DEVELOPER_TOKEN"] = ""

            module_dir = str(Path(__file__).parent)
            if module_dir not in sys.path:
                sys.path.append(module_dir)
            if "timesheet_automation" in sys.modules:
                self.pipeline_module = importlib.reload(sys.modules["timesheet_automation"])
            else:
                import timesheet_automation  # type: ignore

                self.pipeline_module = timesheet_automation
            self.pipeline_module.run_pipeline_with_env_credentials()
        except Exception as exc:  # noqa: BLE001
            success = False
            error_message = str(exc)

        self.after(0, lambda: self._on_pipeline_finished(success, error_message))

    def _on_pipeline_finished(self, success: bool, error_message: Optional[str]) -> None:
        if success:
            self._set_status("Done", "#15803d")
        else:
            self._set_status("Failed", "#b91c1c")
            if error_message:
                messagebox.showerror("Pipeline Error", error_message)

        self.run_button.state(["!disabled"])
        self.load_report()
        self.update_filter_options()
        self.refresh_report_table()
        self.load_log_tail()
        self.pipeline_thread = None

    # ------------------------------------------------------------------ Data handling
    def resolve_paths(self) -> Tuple[Path, Optional[Path]]:
        log_module = sys.modules.get("timesheet_automation")
        report_path: Optional[Path] = None
        if log_module is not None:
            log_path = Path(getattr(log_module, "LOG_FILE", Path()))
            report_attr = getattr(log_module, "REPORT_FILE", None)
            if report_attr:
                report_path = Path(report_attr)
            return log_path, report_path

        base_dir_env = os.getenv("TS_BASE_DIR")
        if base_dir_env:
            base_dir = Path(base_dir_env)
            if not base_dir.is_absolute():
                base_dir = Path(__file__).parent / base_dir
        else:
            base_dir = Path(__file__).parent / "timesheet_automation"
        log_path = base_dir / "logs" / "timesheet_pipeline.log"
        report_path = log_path.parent / "timesheet_report.csv"
        return log_path, report_path

    def load_report(self) -> None:
        _, report_path = self.resolve_paths()
        try:
            if report_path and report_path.exists():
                self.report_df = pd.read_csv(report_path)
            else:
                self.report_df = pd.DataFrame()
        except Exception:
            self.report_df = pd.DataFrame()
        self.columns_sized = False

    def update_filter_options(self) -> None:
        if not self.filter_comboboxes:
            return
        df = self.report_df if not self.report_df.empty else pd.DataFrame()
        for key, combo in self.filter_comboboxes.items():
            if key in df.columns:
                values = sorted(df[key].dropna().astype(str).unique().tolist())
                options = ["All"] + values
            else:
                options = ["All"]
            current = combo.get()
            combo["values"] = options
            if current not in options:
                combo.set("All")

    def refresh_report_table(self) -> None:
        if not hasattr(self, "tree"):
            return
        df = self.apply_filters()
        self.filtered_df = df.copy()
        self.tree.delete(*self.tree.get_children())
        if df.empty:
            return
        for _, row in df.iterrows():
            values = [row.get(col, "") for col in self.columns]
            self.tree.insert("", "end", values=values)
        if not self.columns_sized:
            self.auto_size_columns(df)
            self.columns_sized = True

    def apply_filters(self) -> pd.DataFrame:
        df = self.report_df.copy()
        if df.empty or not self.filter_comboboxes:
            return df

        status_value = self.filter_comboboxes["status"].get()
        employee_value = self.filter_comboboxes["employee_name"].get()
        file_type_value = self.filter_comboboxes["file_type"].get()
        reason_value = self.filter_comboboxes["reason_for_rejection"].get()

        if status_value != "All" and "status" in df.columns:
            df = df[df["status"] == status_value]
        if employee_value != "All" and "employee_name" in df.columns:
            df = df[df["employee_name"] == employee_value]
        if file_type_value != "All" and "file_type" in df.columns:
            df = df[df["file_type"] == file_type_value]
        if reason_value != "All" and "reason_for_rejection" in df.columns:
            df = df[df["reason_for_rejection"] == reason_value]

        start = self.start_date_var.get().strip()
        end = self.end_date_var.get().strip()
        if (start or end) and "timestamp" in df.columns:
            timestamps = pd.to_datetime(df["timestamp"], errors="coerce")
            df = df.assign(_timestamp=timestamps)
            if start:
                df = df[df["_timestamp"] >= pd.to_datetime(start, errors="coerce")]
            if end:
                df = df[df["_timestamp"] <= pd.to_datetime(end, errors="coerce")]
            df = df.drop(columns=["_timestamp"])

        search_text = self.search_var.get().strip().lower()
        if search_text:
            df = df[df.apply(lambda row: any(search_text in str(val).lower() for val in row), axis=1)]

        return df

    def sort_by_column(self, column: str) -> None:
        if self.report_df.empty or column not in self.report_df.columns:
            return
        ascending = not self.sort_state.get(column, False)
        self.sort_state[column] = ascending
        self.report_df = self.report_df.sort_values(by=column, ascending=ascending)
        self.refresh_report_table()

    def clear_filters(self) -> None:
        self.search_var.set("")
        if not self.filter_comboboxes:
            return
        for combo in self.filter_comboboxes.values():
            combo.set("All")
        self.start_date_var.set("")
        self.end_date_var.set("")
        self.refresh_report_table()

    # ------------------------------------------------------------------ Exports
    def export_csv(self) -> None:
        if self.report_df.empty:
            messagebox.showinfo("Export", "No data to export.")
            return
        file_path = filedialog.asksaveasfilename(
            defaultextension=".csv", filetypes=[("CSV files", "*.csv")]
        )
        if file_path:
            self.report_df.to_csv(file_path, index=False)
            messagebox.showinfo("Export", f"Exported to {file_path}")

    def export_excel(self) -> None:
        if self.report_df.empty:
            messagebox.showinfo("Export", "No data to export.")
            return
        file_path = filedialog.asksaveasfilename(
            defaultextension=".xlsx", filetypes=[("Excel files", "*.xlsx")]
        )
        if file_path:
            self.report_df.to_excel(file_path, index=False, engine="openpyxl")
            messagebox.showinfo("Export", f"Exported to {file_path}")

    # ------------------------------------------------------------------ Log handling
    def load_log_tail(self) -> None:
        log_path, report_path = self.resolve_paths()
        lines: List[str] = []
        if log_path and log_path.exists():
            try:
                with log_path.open("r", encoding="utf-8") as fh:
                    lines = list(deque(fh, maxlen=MAX_LOG_LINES))
            except OSError:
                lines = [f"Unable to read pipeline log at {log_path}.\n"]

        if not lines and report_path and report_path.exists():
            try:
                df_preview = pd.read_csv(report_path)
                if not df_preview.empty:
                    tail_df = df_preview.tail(min(len(df_preview), MAX_LOG_LINES))
                    lines = [
                        "Pipeline log empty. Showing recent report rows from timesheet_report.csv:\n\n",
                        tail_df.to_string(index=False),
                        "\n",
                    ]
            except Exception as exc:
                lines = [f"Unable to read pipeline log or report (error: {exc}).\n"]

        if not lines:
            lines = [f"Pipeline log not found at {log_path}. Run the pipeline to generate logs.\n"]

        if len(lines) > MAX_LOG_LINES:
            lines = lines[-MAX_LOG_LINES:]

        self.log_text.config(state="normal")
        self.log_text.delete("1.0", tk.END)
        self.log_text.insert(tk.END, "".join(lines))
        self.log_text.config(state="disabled")
        self.log_text.see("end")

    def schedule_log_refresh(self) -> None:
        self.load_log_tail()
        self.after(5000, self.schedule_log_refresh)

    # ------------------------------------------------------------------ Helpers
    def auto_size_columns(self, df: pd.DataFrame) -> None:
        if not hasattr(self, "tree"):
            return
        style = ttk.Style(self)
        font_name = style.lookup("Treeview", "font")
        if not font_name:
            tree_font = tkfont.nametofont("TkDefaultFont")
        else:
            try:
                tree_font = tkfont.nametofont(font_name)
            except (tk.TclError, KeyError):
                tree_font = tkfont.nametofont("TkDefaultFont")
        sample_df = df.head(25)
        for col in self.columns:
            header_width = tree_font.measure(col) + 24
            sample_values = sample_df[col].astype(str) if col in sample_df.columns else []
            content_width = max((tree_font.measure(value) for value in sample_values), default=0) + 24
            width = max(header_width, content_width, 120)
            self.tree.column(col, width=width)

    def _ensure_initial_sash(self, pane: ttk.PanedWindow, min_width: int) -> None:
        try:
            if pane.winfo_ismapped() and pane.winfo_width() > 1:
                current = pane.sashpos(0)
                if current < min_width:
                    pane.sashpos(0, min_width)
            else:
                self.after(50, lambda: self._ensure_initial_sash(pane, min_width))
        except tk.TclError:
            pass

    def _enforce_min_sash(self, pane: ttk.PanedWindow, min_width: int) -> None:
        try:
            if pane.sashpos(0) < min_width:
                pane.sashpos(0, min_width)
        except tk.TclError:
            pass

    def open_token_help(self) -> None:
        if not self.token_help_url:
            messagebox.showinfo("Storage Token", "No help link available for the selected provider.")
            return
        webbrowser.open(self.token_help_url, new=1)

    def on_tree_double_click(self, _event: tk.Event) -> None:
        if not hasattr(self, "tree"):
            return
        selection = self.tree.selection()
        if not selection:
            return
        item = self.tree.item(selection[0])
        values = item.get("values", [])
        try:
            destination_idx = self.columns.index("destination")
        except ValueError:
            return
        if destination_idx >= len(values):
            return
        target = str(values[destination_idx]).strip()
        if not target:
            return
        self._open_destination(target)

    def _open_destination(self, target: str) -> None:
        normalized = target.strip()
        if not normalized:
            return
        if normalized.startswith(("http://", "https://")):
            webbrowser.open(normalized, new=1)
            return
        path_candidate = Path(normalized).expanduser()
        if path_candidate.exists():
            try:
                if sys.platform.startswith("win"):
                    os.startfile(path_candidate)  # type: ignore[attr-defined]
                elif sys.platform == "darwin":
                    subprocess.run(["open", str(path_candidate)], check=False)
                else:
                    subprocess.run(["xdg-open", str(path_candidate)], check=False)
            except Exception as exc:  # noqa: BLE001
                messagebox.showwarning("Open Destination", f"Unable to open {normalized}: {exc}")
        else:
            messagebox.showinfo("Open Destination", f"Destination not found: {normalized}")

    def _set_status(self, message: str, color: str) -> None:
        self.status_message_var.set(message)
        if hasattr(self, "status_label"):
            self.status_label.configure(foreground=color)


def main() -> None:
    app = TimesheetApp()
    app.mainloop()


if __name__ == "__main__":
    main()


