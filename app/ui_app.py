"""Main tkinter UI for Travel Expense Evidence Builder."""
from __future__ import annotations

import queue
import threading
from datetime import datetime
from pathlib import Path
from tkinter import (
    END, BOTH, LEFT, RIGHT, TOP, BOTTOM, X, Y, YES, NO,
    BooleanVar, StringVar,
    filedialog, messagebox, ttk
)
import tkinter as tk
from typing import Optional

from app.config import (
    APP_NAME,
    APP_SUBTITLE,
    APP_VERSION,
    DEFAULT_COUNTRY,
    DEFAULT_DESKTOP,
    DEFAULT_PROJECT,
    DEFAULT_TRAVELER,
    ENGIE_COLORS,
    OUTPUT_SUBFOLDER,
    STATUS_COLORS,
    STATUS_EXCEL_CREATED,
    STATUS_ERROR,
    STATUS_FX_UPDATED,
    STATUS_PDF_CREATED,
    STATUS_READY,
    STATUS_SCANNING,
    STATUS_WAITING_FX,
    STATUS_WORD_CREATED,
)
from app.file_preview import open_file, open_file_location
from app.folder_scanner import EvidenceFile, scan_folder
from app.logger_setup import get_logger, setup_logger

logger = get_logger()

C = ENGIE_COLORS


class TravelExpenseApp:
    """Main application window."""

    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title(f"{APP_NAME} v{APP_VERSION}")
        self.root.geometry("1200x720")
        self.root.minsize(1000, 600)
        self.root.configure(bg=C["light_gray"])

        # State
        self.scanned_files: list[EvidenceFile] = []
        self.excel_path: Optional[Path] = None
        self.word_path: Optional[Path] = None
        self.pdf_path: Optional[Path] = None
        self.output_dir: Optional[Path] = None
        self._processing = False
        self._log_queue: queue.Queue = queue.Queue()

        # Vars
        self.travel_month_var = StringVar()
        self.traveler_var = StringVar(value=DEFAULT_TRAVELER)
        self.project_var = StringVar(value=DEFAULT_PROJECT)
        self.country_var = StringVar(value=DEFAULT_COUNTRY)
        self.source_folder_var = StringVar()
        self.output_folder_var = StringVar()
        self.generated_by_var = StringVar(value="Travel Expense Evidence Builder")

        self._build_ui()
        self._set_status(STATUS_READY)
        self._poll_log_queue()

    # -- UI construction ------------------------------------------------------

    def _build_ui(self) -> None:
        self._build_header()
        self._build_main_area()
        self._build_bottom_bar()

    def _build_header(self) -> None:
        header = tk.Frame(self.root, bg=C["navy"], height=70)
        header.pack(fill=X, side=TOP)
        header.pack_propagate(False)

        left_header = tk.Frame(header, bg=C["navy"])
        left_header.pack(side=LEFT, padx=20, pady=10)

        tk.Label(
            left_header, text=APP_NAME,
            font=("Calibri", 16, "bold"),
            bg=C["navy"], fg=C["white"],
        ).pack(anchor="w")

        tk.Label(
            left_header, text=APP_SUBTITLE,
            font=("Calibri", 10),
            bg=C["navy"], fg=C["light_blue"],
        ).pack(anchor="w")

        # Status badge
        right_header = tk.Frame(header, bg=C["navy"])
        right_header.pack(side=RIGHT, padx=20, pady=15)

        self.status_label = tk.Label(
            right_header, text="● Ready",
            font=("Calibri", 11, "bold"),
            bg=C["navy"], fg=C["medium_gray"],
        )
        self.status_label.pack()

    def _build_main_area(self) -> None:
        main = tk.Frame(self.root, bg=C["light_gray"])
        main.pack(fill=BOTH, expand=True, padx=8, pady=8)

        # Left panel (~25%)
        self._build_left_panel(main)
        # Right panel (~30%)
        self._build_right_panel(main)
        # Middle panel (~45%)
        self._build_middle_panel(main)

    def _build_left_panel(self, parent: tk.Frame) -> None:
        outer = tk.Frame(parent, bg=C["medium_gray"], bd=1, relief="flat", width=300)
        outer.pack(side=LEFT, fill=Y, padx=(0, 4), pady=2)
        outer.pack_propagate(False)

        title_bar = tk.Frame(outer, bg=C["dark_gray"], height=28)
        title_bar.pack(fill=X)
        title_bar.pack_propagate(False)
        tk.Label(title_bar, text="Travel Setup", font=("Calibri", 10, "bold"),
                 bg=C["dark_gray"], fg=C["white"], padx=8).pack(side=LEFT, pady=4)

        canvas = tk.Canvas(outer, bg=C["white"], highlightthickness=0)
        scrollbar = ttk.Scrollbar(outer, orient="vertical", command=canvas.yview)
        inner = tk.Frame(canvas, bg=C["white"])

        inner.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=inner, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        scrollbar.pack(side=RIGHT, fill=Y)
        canvas.pack(side=LEFT, fill=BOTH, expand=True)

        pad = {"padx": 10, "pady": 4}

        def labeled_entry(label_text: str, var: StringVar) -> None:
            tk.Label(inner, text=label_text, font=("Calibri", 9, "bold"),
                     bg=C["white"], fg=C["dark_gray"]).pack(anchor="w", **pad)
            e = tk.Entry(inner, textvariable=var, font=("Calibri", 9),
                         bg=C["light_gray"], relief="flat", bd=1)
            e.pack(fill=X, padx=10, pady=(0, 2))

        labeled_entry("Travel Month", self.travel_month_var)
        labeled_entry("Traveler Name", self.traveler_var)
        labeled_entry("Project", self.project_var)
        labeled_entry("Country", self.country_var)
        labeled_entry("Generated By", self.generated_by_var)

        # Source folder
        tk.Label(inner, text="Source Folder", font=("Calibri", 9, "bold"),
                 bg=C["white"], fg=C["dark_gray"]).pack(anchor="w", **pad)
        src_frame = tk.Frame(inner, bg=C["white"])
        src_frame.pack(fill=X, padx=10, pady=(0, 2))
        tk.Entry(src_frame, textvariable=self.source_folder_var, font=("Calibri", 8),
                 bg=C["light_gray"], relief="flat").pack(side=LEFT, fill=X, expand=True)
        tk.Button(src_frame, text="Browse", font=("Calibri", 8),
                  bg=C["blue"], fg=C["white"], relief="flat", cursor="hand2",
                  command=self._browse_source_folder).pack(side=RIGHT, padx=(4, 0))

        # Output folder
        tk.Label(inner, text="Output Folder", font=("Calibri", 9, "bold"),
                 bg=C["white"], fg=C["dark_gray"]).pack(anchor="w", **pad)
        out_frame = tk.Frame(inner, bg=C["white"])
        out_frame.pack(fill=X, padx=10, pady=(0, 2))
        tk.Entry(out_frame, textvariable=self.output_folder_var, font=("Calibri", 8),
                 bg=C["light_gray"], relief="flat").pack(side=LEFT, fill=X, expand=True)
        tk.Button(out_frame, text="Browse", font=("Calibri", 8),
                  bg=C["blue"], fg=C["white"], relief="flat", cursor="hand2",
                  command=self._browse_output_folder).pack(side=RIGHT, padx=(4, 0))

    def _build_middle_panel(self, parent: tk.Frame) -> None:
        outer = tk.Frame(parent, bg=C["medium_gray"], bd=1, relief="flat")
        outer.pack(side=LEFT, fill=BOTH, expand=True, padx=(0, 4), pady=2)

        title_bar = tk.Frame(outer, bg=C["dark_gray"], height=28)
        title_bar.pack(fill=X)
        title_bar.pack_propagate(False)
        tk.Label(title_bar, text="Detected Evidence Files", font=("Calibri", 10, "bold"),
                 bg=C["dark_gray"], fg=C["white"], padx=8).pack(side=LEFT, pady=4)

        self.file_count_label = tk.Label(title_bar, text="0 files",
                                          font=("Calibri", 9), bg=C["dark_gray"], fg=C["cyan"])
        self.file_count_label.pack(side=RIGHT, padx=10)

        inner = tk.Frame(outer, bg=C["white"])
        inner.pack(fill=BOTH, expand=True, padx=1, pady=1)

        columns = ("Include", "Seq", "File Name", "Type", "Detected Date", "Method", "Size KB", "Modified", "Status")
        self.tree = ttk.Treeview(inner, columns=columns, show="headings", selectmode="browse")

        style = ttk.Style()
        style.configure("Treeview.Heading",
                         background=C["navy"], foreground=C["white"],
                         font=("Calibri", 9, "bold"))
        style.configure("Treeview", font=("Calibri", 9), rowheight=22)
        style.map("Treeview", background=[("selected", C["light_blue"])],
                  foreground=[("selected", C["dark_gray"])])

        col_widths = {"Include": 55, "Seq": 40, "File Name": 200, "Type": 50,
                      "Detected Date": 90, "Method": 110, "Size KB": 65, "Modified": 130, "Status": 100}
        for col in columns:
            self.tree.heading(col, text=col)
            self.tree.column(col, width=col_widths.get(col, 80), anchor="center")

        vsb = ttk.Scrollbar(inner, orient="vertical", command=self.tree.yview)
        hsb = ttk.Scrollbar(inner, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

        self.tree.pack(side=LEFT, fill=BOTH, expand=True)
        vsb.pack(side=RIGHT, fill=Y)
        hsb.pack(side=BOTTOM, fill=X)

        self.tree.bind("<Double-1>", self._on_tree_double_click)
        self.tree.bind("<Button-3>", self._on_tree_right_click)

        # Context menu
        self.context_menu = tk.Menu(self.root, tearoff=0)
        self.context_menu.add_command(label="Open file", command=self._ctx_open_file)
        self.context_menu.add_command(label="Open file location", command=self._ctx_open_location)
        self.context_menu.add_separator()
        self.context_menu.add_command(label="Remove from current selection", command=self._ctx_remove)
        self.context_menu.add_command(label="Include again", command=self._ctx_include)

    def _build_right_panel(self, parent: tk.Frame) -> None:
        outer = tk.Frame(parent, bg=C["medium_gray"], bd=1, relief="flat", width=340)
        outer.pack(side=RIGHT, fill=Y, padx=0, pady=2)
        outer.pack_propagate(False)

        title_bar = tk.Frame(outer, bg=C["dark_gray"], height=28)
        title_bar.pack(fill=X)
        title_bar.pack_propagate(False)
        tk.Label(title_bar, text="Created Files & Process Log", font=("Calibri", 10, "bold"),
                 bg=C["dark_gray"], fg=C["white"], padx=8).pack(side=LEFT, pady=4)

        inner = tk.Frame(outer, bg=C["white"])
        inner.pack(fill=BOTH, expand=True, padx=1, pady=1)

        # Created files section
        tk.Label(inner, text="Created Files", font=("Calibri", 9, "bold"),
                 bg=C["white"], fg=C["dark_gray"]).pack(anchor="w", padx=8, pady=(6, 2))

        files_frame = tk.Frame(inner, bg=C["white"])
        files_frame.pack(fill=X, padx=8, pady=(0, 4))

        self.files_listbox = tk.Listbox(
            files_frame, font=("Calibri", 8), height=6,
            bg=C["light_gray"], fg=C["dark_gray"],
            selectbackground=C["light_blue"], activestyle="none",
            relief="flat", bd=1,
        )
        self.files_listbox.pack(fill=X)
        self.files_listbox.bind("<Double-1>", self._on_files_listbox_double_click)
        self._created_files: list[Path] = []

        # Log section
        tk.Label(inner, text="Process Log", font=("Calibri", 9, "bold"),
                 bg=C["white"], fg=C["dark_gray"]).pack(anchor="w", padx=8, pady=(4, 2))

        log_frame = tk.Frame(inner, bg=C["white"])
        log_frame.pack(fill=BOTH, expand=True, padx=8, pady=(0, 8))

        self.log_text = tk.Text(
            log_frame, font=("Consolas", 8), height=15,
            bg=C["white"], fg=C["dark_gray"],
            state="disabled", wrap="word", relief="flat", bd=1,
        )
        log_vsb = ttk.Scrollbar(log_frame, orient="vertical", command=self.log_text.yview)
        self.log_text.configure(yscrollcommand=log_vsb.set)
        self.log_text.pack(side=LEFT, fill=BOTH, expand=True)
        log_vsb.pack(side=RIGHT, fill=Y)

        # Configure log tags
        self.log_text.tag_configure("warning", foreground=C["warning"])
        self.log_text.tag_configure("error", foreground=C["error"])
        self.log_text.tag_configure("success", foreground=C["success"])
        self.log_text.tag_configure("info", foreground=C["dark_gray"])

    def _build_bottom_bar(self) -> None:
        bar = tk.Frame(self.root, bg=C["medium_gray"], height=55)
        bar.pack(fill=X, side=BOTTOM)
        bar.pack_propagate(False)

        inner = tk.Frame(bar, bg=C["medium_gray"])
        inner.pack(expand=True, fill=BOTH)

        def primary_btn(text: str, cmd) -> tk.Button:
            return tk.Button(
                inner, text=text, command=cmd,
                font=("Calibri", 9, "bold"),
                bg=C["blue"], fg=C["white"],
                relief="flat", cursor="hand2",
                padx=12, pady=6,
                activebackground=C["cyan"], activeforeground=C["white"],
            )

        def secondary_btn(text: str, cmd) -> tk.Button:
            return tk.Button(
                inner, text=text, command=cmd,
                font=("Calibri", 9),
                bg=C["medium_gray"], fg=C["dark_gray"],
                relief="flat", cursor="hand2",
                padx=12, pady=6,
            )

        secondary_btn("Select Folder", self._browse_source_folder).pack(side=LEFT, padx=(10, 4), pady=10)
        primary_btn("Scan Evidence Files", self._cmd_scan).pack(side=LEFT, padx=4, pady=10)
        self.btn_excel = primary_btn("Create Excel Base", self._cmd_create_excel)
        self.btn_excel.pack(side=LEFT, padx=4, pady=10)
        self.btn_fx = primary_btn("Update FX and KPIs", self._cmd_update_fx)
        self.btn_fx.pack(side=LEFT, padx=4, pady=10)
        self.btn_word = primary_btn("Create Word Evidence Pack", self._cmd_create_word)
        self.btn_word.pack(side=LEFT, padx=4, pady=10)
        self.btn_pdf = primary_btn("Create PDF Copy", self._cmd_create_pdf)
        self.btn_pdf.pack(side=LEFT, padx=4, pady=10)

        secondary_btn("Open Output Folder", self._cmd_open_output).pack(side=LEFT, padx=4, pady=10)
        secondary_btn("Exit", self.root.quit).pack(side=RIGHT, padx=(4, 10), pady=10)

        self._update_button_states()

    # -- Status & logging -----------------------------------------------------

    def _set_status(self, status: str) -> None:
        color = STATUS_COLORS.get(status, C["medium_gray"])
        self.status_label.config(text=f"● {status}", fg=color)

    def _log(self, message: str, level: str = "info") -> None:
        self._log_queue.put((message, level))
        if level == "error":
            logger.error(message)
        elif level == "warning":
            logger.warning(message)
        else:
            logger.info(message)

    def _poll_log_queue(self) -> None:
        try:
            while True:
                message, level = self._log_queue.get_nowait()
                self.log_text.configure(state="normal")
                ts = datetime.now().strftime("%H:%M:%S")
                self.log_text.insert(END, f"[{ts}] {message}\n", level)
                self.log_text.see(END)
                self.log_text.configure(state="disabled")
        except queue.Empty:
            pass
        self.root.after(100, self._poll_log_queue)

    def _update_button_states(self) -> None:
        has_files = bool(self.scanned_files)
        has_excel = self.excel_path is not None
        has_word = self.word_path is not None
        processing = self._processing

        def state(enabled: bool) -> str:
            return "normal" if (enabled and not processing) else "disabled"

        def btn_color(btn: tk.Button, enabled: bool) -> None:
            if enabled and not processing:
                btn.config(bg=C["blue"], fg=C["white"], cursor="hand2")
            else:
                btn.config(bg=C["medium_gray"], fg=C["dark_gray"], cursor="")

        btn_color(self.btn_excel, has_files)
        self.btn_excel.config(state=state(has_files))
        btn_color(self.btn_fx, has_excel)
        self.btn_fx.config(state=state(has_excel))
        btn_color(self.btn_word, has_excel)
        self.btn_word.config(state=state(has_excel))
        btn_color(self.btn_pdf, has_word)
        self.btn_pdf.config(state=state(has_word))

    def _add_created_file(self, path: Path) -> None:
        self._created_files.append(path)
        self.files_listbox.insert(END, f"[{path.suffix.upper().lstrip('.')}] {path.name}")

    # -- Folder browsing -------------------------------------------------------

    def _browse_source_folder(self) -> None:
        initial = self.source_folder_var.get() or str(DEFAULT_DESKTOP)
        folder = filedialog.askdirectory(
            title="Select Travel Expense Folder",
            initialdir=initial,
        )
        if folder:
            self.source_folder_var.set(folder)
            default_output = str(Path(folder) / OUTPUT_SUBFOLDER)
            self.output_folder_var.set(default_output)
            # Try to derive travel month from folder name
            folder_name = Path(folder).name
            if not self.travel_month_var.get():
                self.travel_month_var.set(folder_name)
            self._log(f"Source folder selected: {folder}")

    def _browse_output_folder(self) -> None:
        initial = self.output_folder_var.get() or str(DEFAULT_DESKTOP)
        folder = filedialog.askdirectory(title="Select Output Folder", initialdir=initial)
        if folder:
            self.output_folder_var.set(folder)

    # -- Tree interactions -----------------------------------------------------

    def _on_tree_double_click(self, event) -> None:
        item = self.tree.focus()
        if not item:
            return
        idx = self._tree_item_to_index(item)
        if idx is not None:
            open_file(self.scanned_files[idx].file_path)

    def _on_tree_right_click(self, event) -> None:
        item = self.tree.identify_row(event.y)
        if item:
            self.tree.selection_set(item)
            self.tree.focus(item)
            self.context_menu.tk_popup(event.x_root, event.y_root)

    def _tree_item_to_index(self, item: str) -> Optional[int]:
        children = self.tree.get_children()
        try:
            return list(children).index(item)
        except ValueError:
            return None

    def _ctx_open_file(self) -> None:
        item = self.tree.focus()
        idx = self._tree_item_to_index(item)
        if idx is not None:
            open_file(self.scanned_files[idx].file_path)

    def _ctx_open_location(self) -> None:
        item = self.tree.focus()
        idx = self._tree_item_to_index(item)
        if idx is not None:
            open_file_location(self.scanned_files[idx].file_path)

    def _ctx_remove(self) -> None:
        item = self.tree.focus()
        idx = self._tree_item_to_index(item)
        if idx is not None:
            self.scanned_files[idx].include = False
            self._refresh_tree_row(item, self.scanned_files[idx])
            self._log(f"Removed from selection (file NOT deleted): {self.scanned_files[idx].file_name}")

    def _ctx_include(self) -> None:
        item = self.tree.focus()
        idx = self._tree_item_to_index(item)
        if idx is not None:
            self.scanned_files[idx].include = True
            self._refresh_tree_row(item, self.scanned_files[idx])
            self._log(f"Re-included: {self.scanned_files[idx].file_name}")

    def _refresh_tree_row(self, item: str, ef: EvidenceFile) -> None:
        self.tree.item(item, values=(
            "YES" if ef.include else "NO",
            ef.sequence,
            ef.file_name,
            ef.file_type,
            ef.detected_date_str,
            ef.date_detection_method,
            ef.file_size_kb,
            ef.modified_date_str,
            ef.status,
        ), tags=("excluded",) if not ef.include else ())
        self.tree.tag_configure("excluded", foreground=C["medium_gray"])

    def _on_files_listbox_double_click(self, event) -> None:
        selection = self.files_listbox.curselection()
        if selection:
            idx = selection[0]
            if idx < len(self._created_files):
                open_file(self._created_files[idx])

    # -- Commands --------------------------------------------------------------

    def _cmd_scan(self) -> None:
        folder = self.source_folder_var.get().strip()
        if not folder:
            messagebox.showwarning("No Folder", "Please select a source folder first.")
            return
        self._run_in_thread(self._do_scan, folder)

    def _do_scan(self, folder: str) -> None:
        self._set_status(STATUS_SCANNING)
        self._log("[1/6] Scanning evidence files...")
        try:
            files = scan_folder(Path(folder))
            self.scanned_files = files
            self.root.after(0, self._populate_tree)
            count = len(files)
            self._log(f"Scan complete. {count} evidence file(s) detected.", "success")
            self._set_status(STATUS_READY)
        except Exception as e:
            self._log(f"Scan failed: {e}", "error")
            self._set_status(STATUS_ERROR)

    def _populate_tree(self) -> None:
        for item in self.tree.get_children():
            self.tree.delete(item)
        for ef in self.scanned_files:
            self.tree.insert("", END, values=(
                "YES" if ef.include else "NO",
                ef.sequence,
                ef.file_name,
                ef.file_type,
                ef.detected_date_str,
                ef.date_detection_method,
                ef.file_size_kb,
                ef.modified_date_str,
                ef.status,
            ))
        self.file_count_label.config(text=f"{len(self.scanned_files)} files")
        self._update_button_states()

    def _cmd_create_excel(self) -> None:
        if not self.scanned_files:
            messagebox.showwarning("No Files", "Please scan a folder first.")
            return
        output_folder = self.output_folder_var.get().strip()
        if not output_folder:
            src = self.source_folder_var.get().strip()
            output_folder = str(Path(src) / OUTPUT_SUBFOLDER) if src else ""
        if not output_folder:
            messagebox.showwarning("No Output Folder", "Please set an output folder.")
            return
        self._run_in_thread(self._do_create_excel, output_folder)

    def _do_create_excel(self, output_folder: str) -> None:
        from app.expense_excel_builder import build_excel_base
        self._log("[2/6] Creating Excel base...")
        self._set_status("Excel Created")
        try:
            included = [ef for ef in self.scanned_files if ef.include]
            excel_path = build_excel_base(
                files=included,
                output_dir=Path(output_folder),
                travel_month=self.travel_month_var.get(),
                traveler=self.traveler_var.get(),
                project=self.project_var.get(),
                country=self.country_var.get(),
                source_folder=self.source_folder_var.get(),
            )
            self.excel_path = excel_path
            self.output_dir = excel_path.parent
            self.root.after(0, lambda: self._add_created_file(excel_path))
            self._log(f"Excel base created: {excel_path.name}", "success")
            self._log("[3/6] FX_Rates sheet prepared. Please complete FX_Rates manually before updating.")
            self._set_status(STATUS_WAITING_FX)
            messagebox.showinfo(
                "Excel Created",
                f"Excel base created:\n{excel_path}\n\n"
                "Please complete the FX_Rates sheet manually before running Update FX and KPIs."
            )
        except Exception as e:
            self._log(f"Excel creation failed: {e}", "error")
            self._set_status(STATUS_ERROR)
        finally:
            self.root.after(0, self._update_button_states)

    def _cmd_update_fx(self) -> None:
        if not self.excel_path or not self.excel_path.exists():
            excel_file = filedialog.askopenfilename(
                title="Select Generated Excel File",
                filetypes=[("Excel files", "*.xlsx")],
                initialdir=str(self.output_dir or DEFAULT_DESKTOP),
            )
            if not excel_file:
                return
            self.excel_path = Path(excel_file)
        self._run_in_thread(self._do_update_fx)

    def _do_update_fx(self) -> None:
        from app.fx_rates import apply_fx_and_calculate
        from app.kpi_builder import update_kpi_dashboard
        self._log("[4/6] Updating FX and KPIs...")
        try:
            updated_path = apply_fx_and_calculate(self.excel_path)
            update_kpi_dashboard(updated_path)
            self.excel_path = updated_path
            self.output_dir = updated_path.parent
            self.root.after(0, lambda: self._add_created_file(updated_path))
            self._log(f"FX updated Excel saved: {updated_path.name}", "success")
            self._set_status(STATUS_FX_UPDATED)
        except Exception as e:
            self._log(f"FX update failed: {e}", "error")
            self._set_status(STATUS_ERROR)
        finally:
            self.root.after(0, self._update_button_states)

    def _cmd_create_word(self) -> None:
        if not self.excel_path or not self.excel_path.exists():
            excel_file = filedialog.askopenfilename(
                title="Select Excel File",
                filetypes=[("Excel files", "*.xlsx")],
                initialdir=str(self.output_dir or DEFAULT_DESKTOP),
            )
            if not excel_file:
                return
            self.excel_path = Path(excel_file)

        # Warn if FX not updated
        if "fx_updated" not in self.excel_path.name:
            proceed = messagebox.askyesno(
                "FX Not Updated",
                "FX and KPI update has not been completed.\n\n"
                "Word will be generated from the base Excel. Totals may be incomplete.\n\n"
                "Continue anyway?"
            )
            if not proceed:
                return

        output_dir = self.output_dir or self.excel_path.parent
        self._run_in_thread(self._do_create_word, output_dir)

    def _do_create_word(self, output_dir: Path) -> None:
        from app.word_builder import build_word
        self._log("[5/6] Creating Word evidence pack...")
        try:
            word_path = build_word(
                excel_path=self.excel_path,
                output_dir=output_dir,
                travel_month=self.travel_month_var.get(),
                traveler=self.traveler_var.get(),
                project=self.project_var.get(),
                country=self.country_var.get(),
            )
            self.word_path = word_path
            self.root.after(0, lambda: self._add_created_file(word_path))
            self._log(f"Word evidence pack created: {word_path.name}", "success")
            self._set_status(STATUS_WORD_CREATED)
        except Exception as e:
            self._log(f"Word creation failed: {e}", "error")
            self._set_status(STATUS_ERROR)
        finally:
            self.root.after(0, self._update_button_states)

    def _cmd_create_pdf(self) -> None:
        if not self.word_path or not self.word_path.exists():
            word_file = filedialog.askopenfilename(
                title="Select Validated Word File",
                filetypes=[("Word documents", "*.docx")],
                initialdir=str(self.output_dir or DEFAULT_DESKTOP),
            )
            if not word_file:
                return
            self.word_path = Path(word_file)
        self._run_in_thread(self._do_create_pdf)

    def _do_create_pdf(self) -> None:
        from app.pdf_builder import build_pdf
        self._log("[6/6] Creating PDF copy...")
        try:
            pdf_path = build_pdf(self.word_path)
            if pdf_path:
                self.pdf_path = pdf_path
                self.root.after(0, lambda: self._add_created_file(pdf_path))
                self._log(f"PDF created: {pdf_path.name}", "success")
                self._set_status(STATUS_PDF_CREATED)
            else:
                self._log("PDF export skipped because Microsoft Word automation is unavailable.", "warning")
        except Exception as e:
            self._log(f"PDF creation failed: {e}", "error")
            self._set_status(STATUS_ERROR)
        finally:
            self.root.after(0, self._update_button_states)

    def _cmd_open_output(self) -> None:
        folder = self.output_dir or (Path(self.output_folder_var.get()) if self.output_folder_var.get() else None)
        if folder and folder.exists():
            open_file_location(folder)
        else:
            messagebox.showinfo("No Output", "No output folder has been created yet.")

    # -- Thread helper ---------------------------------------------------------

    def _run_in_thread(self, fn, *args) -> None:
        self._processing = True
        self._update_button_states()

        def target():
            try:
                fn(*args)
            finally:
                self._processing = False
                self.root.after(0, self._update_button_states)

        t = threading.Thread(target=target, daemon=True)
        t.start()
