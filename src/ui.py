from __future__ import annotations

import sys
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

try:
    from tkinterdnd2 import DND_FILES, TkinterDnD
except ImportError:  # graceful fallback for source inspection without optional package
    DND_FILES = None
    TkinterDnD = None

from .cleaner import clean_import_file
from .exporter import export_csv, export_xlsx, scan_folders
from .importer import read_import_file
from .models import FileRecord, ValidationStatus
from .renamer import rename_files
from .reporter import save_report
from .transaction import execute_rollback, find_latest_transaction, mark_rolled_back, rollback_records, save_transaction
from .validator import changed_extension_records, normalize_records_to_original_extension, validate_records


APP_TITLE = "File Renaming Utility"
APP_VERSION = "1.2"
APP_COPYRIGHT = "© yogihit@gmail.com August 2026"


_Base = TkinterDnD.Tk if TkinterDnD else tk.Tk


class Application(_Base):
    def __init__(self):
        super().__init__()
        self.title(APP_TITLE)
        work_x, work_y, work_w, work_h = self._current_display_work_area()
        # Deliberate, fixed design size for the main utility window.
        # The application opens centered on the active display. Users can
        # resize it smaller, but cannot make it wider than the designed width.
        # The content surface supplies vertical scrolling if the user shrinks
        # the window below the content height.
        design_w = 1200
        design_h = 820
        init_w = min(design_w, max(work_w - 24, 760))
        init_h = min(design_h, max(work_h - 24, 560))
        self._max_window_width = init_w
        x = work_x + max((work_w - init_w) // 2, 0)
        y = work_y + max((work_h - init_h) // 2, 0)
        self.geometry(f"{init_w}x{init_h}+{x}+{y}")
        self.resizable(True, True)
        self.maxsize(init_w, work_h)
        self.minsize(min(860, init_w), min(560, init_h))
        self.selected_folders: list[str] = []
        self.validation_results = []
        self.validation_summary = None
        self.import_path = tk.StringVar()
        self.rollback_path = tk.StringVar()
        self.status_var = tk.StringVar(value="Ready")
        self.rollback_results: list = []
        self.rollback_transaction_path: Path | None = None
        self.rollback_transaction_data: dict | None = None
        self.preview_window = None
        self.preview_tree = None
        self.preview_results = []
        self.preview_sort_reverse: dict[str, bool] = {}
        self._set_window_icon()
        self._build_style()
        self._build_ui()
        self._setup_drag_drop()

    def _current_display_work_area(self):
        """Return the working area of the display containing the mouse pointer."""
        if sys.platform.startswith("win"):
            try:
                import ctypes
                from ctypes import wintypes

                class POINT(ctypes.Structure):
                    _fields_ = [("x", wintypes.LONG), ("y", wintypes.LONG)]

                class RECT(ctypes.Structure):
                    _fields_ = [("left", wintypes.LONG), ("top", wintypes.LONG),
                                 ("right", wintypes.LONG), ("bottom", wintypes.LONG)]

                class MONITORINFO(ctypes.Structure):
                    _fields_ = [("cbSize", wintypes.DWORD), ("rcMonitor", RECT),
                                 ("rcWork", RECT), ("dwFlags", wintypes.DWORD)]

                point = POINT(self.winfo_pointerx(), self.winfo_pointery())
                user32 = ctypes.windll.user32
                monitor = user32.MonitorFromPoint(point, 2)  # MONITOR_DEFAULTTONEAREST
                info = MONITORINFO()
                info.cbSize = ctypes.sizeof(MONITORINFO)
                if monitor and user32.GetMonitorInfoW(monitor, ctypes.byref(info)):
                    r = info.rcWork
                    return r.left, r.top, r.right - r.left, r.bottom - r.top
            except Exception:
                pass

        return 0, 0, self.winfo_screenwidth(), self.winfo_screenheight()

    def _build_style(self):
        style = ttk.Style(self)
        try:
            style.theme_use("vista")
        except tk.TclError:
            pass
        style.configure("Title.TLabel", font=("Segoe UI", 18, "bold"))
        style.configure("Section.TLabel", font=("Segoe UI", 12, "bold"))
        style.configure("Primary.TButton", font=("Segoe UI", 10, "bold"))
        style.configure("Summary.TLabel", font=("Segoe UI", 10))

    def _build_ui(self):
        # Scrollable application surface. This keeps the utility usable on
        # smaller screens while still allowing the window to be resized.
        outer = ttk.Frame(self)
        outer.pack(fill="both", expand=True)
        canvas = tk.Canvas(outer, highlightthickness=0, borderwidth=0)
        scroll_y = ttk.Scrollbar(outer, orient="vertical", command=canvas.yview)
        scroll_x = ttk.Scrollbar(outer, orient="horizontal", command=canvas.xview)
        canvas.configure(yscrollcommand=scroll_y.set, xscrollcommand=scroll_x.set)
        canvas.grid(row=0, column=0, sticky="nsew")
        scroll_y.grid(row=0, column=1, sticky="ns")
        scroll_x.grid(row=1, column=0, sticky="ew")
        outer.rowconfigure(0, weight=1)
        outer.columnconfigure(0, weight=1)

        root = ttk.Frame(canvas, padding=16)
        self._main_scroll_canvas = canvas
        canvas_window = canvas.create_window((0, 0), window=root, anchor="nw")

        def update_scrollbars(_event=None):
            bbox = canvas.bbox("all")
            if not bbox:
                return
            content_w = bbox[2] - bbox[0]
            content_h = bbox[3] - bbox[1]
            viewport_w = canvas.winfo_width()
            viewport_h = canvas.winfo_height()
            need_x = content_w > viewport_w + 2
            need_y = content_h > viewport_h + 2

            if need_y:
                if not scroll_y.winfo_ismapped():
                    scroll_y.grid()
            elif scroll_y.winfo_ismapped():
                scroll_y.grid_remove()

            if need_x:
                if not scroll_x.winfo_ismapped():
                    scroll_x.grid()
            elif scroll_x.winfo_ismapped():
                scroll_x.grid_remove()

        def on_root_configure(_event=None):
            canvas.configure(scrollregion=canvas.bbox("all"))
            canvas.after_idle(update_scrollbars)

        def on_canvas_configure(event):
            requested_w = root.winfo_reqwidth()
            requested_h = root.winfo_reqheight()
            width = max(requested_w, event.width)
            height = max(requested_h, event.height)
            canvas.itemconfigure(canvas_window, width=width, height=height)
            canvas.after_idle(update_scrollbars)

        root.bind("<Configure>", on_root_configure)
        canvas.bind("<Configure>", on_canvas_configure)
        self.bind_all("<MouseWheel>", self._on_mousewheel, add="+")

        header = ttk.Frame(root)
        header.pack(fill="x", pady=(0, 12))
        title_block = ttk.Frame(header)
        title_block.pack(side="left", fill="x", expand=True)
        ttk.Label(title_block, text=APP_TITLE, style="Title.TLabel").pack(anchor="w")
        ttk.Label(title_block, text="File-name export, validation and controlled rename", foreground="#555").pack(anchor="w", pady=(2, 0))
        about_menu = tk.Menu(self, tearoff=False)
        about_menu.add_command(label="Version", command=self.show_about)
        about_menu.add_command(label="Help", command=self.open_help)
        about_btn = ttk.Menubutton(header, text="About", direction="below")
        about_btn["menu"] = about_menu
        about_btn.pack(side="right", padx=(12, 0), pady=(3, 0))

        export_frame = ttk.LabelFrame(root, text="MODE 1  |  EXPORT FILE LIST", padding=12)
        export_frame.pack(fill="x", pady=(0, 10))
        export_frame.columnconfigure(1, weight=1)
        ttk.Label(export_frame, text="Selected folders").grid(row=0, column=0, sticky="w")
        self.folder_count = ttk.Label(export_frame, text="0")
        self.folder_count.grid(row=0, column=1, sticky="w", padx=(6, 0))
        btns = ttk.Frame(export_frame)
        btns.grid(row=1, column=0, columnspan=3, sticky="w", pady=(8, 8))
        ttk.Button(btns, text="Add Folder", command=self.add_folder).pack(side="left")
        ttk.Button(btns, text="Remove", command=self.remove_folder).pack(side="left", padx=6)
        ttk.Button(btns, text="Clear", command=self.clear_folders).pack(side="left")
        self.drop_hint = ttk.Label(btns, text="  or drag folder(s) into the list", foreground="#666")
        self.drop_hint.pack(side="left", padx=(12, 0))
        self.folder_list = tk.Listbox(export_frame, height=4, selectmode=tk.EXTENDED)
        self.folder_list.grid(row=2, column=0, columnspan=3, sticky="ew")
        ttk.Label(export_frame, text="Export format is selected in the Windows Save As dialog.", foreground="#666").grid(row=3, column=0, columnspan=3, sticky="w", pady=(10, 0))
        ttk.Button(export_frame, text="EXPORT FILE LIST", style="Primary.TButton", command=self.export_files).grid(row=4, column=0, columnspan=3, sticky="w", pady=(12, 0))

        import_frame = ttk.LabelFrame(root, text="MODE 2  |  IMPORT & RENAME", padding=12)
        import_frame.pack(fill="x", pady=(0, 10))
        import_frame.columnconfigure(1, weight=1)
        ttk.Label(import_frame, text="Excel / CSV").grid(row=0, column=0, sticky="w")
        ttk.Entry(import_frame, textvariable=self.import_path).grid(row=0, column=1, sticky="ew", padx=8)
        ttk.Button(import_frame, text="Browse...", command=self.browse_import).grid(row=0, column=2)
        action_row = ttk.Frame(import_frame)
        action_row.grid(row=1, column=0, columnspan=3, sticky="w", pady=(10, 0))
        ttk.Button(action_row, text="CLEAN FILE NAMES", command=self.clean_names).pack(side="left")
        ttk.Button(action_row, text="VALIDATE & PREVIEW", style="Primary.TButton", command=self.validate_import).pack(side="left", padx=(8, 0))
        ttk.Label(import_frame, text="CLEAN FILE NAMES works on Column C only and saves a new *_Cleaned file. A/B/D are unchanged.", foreground="#666").grid(row=2, column=0, columnspan=3, sticky="w", pady=(7, 0))

        rollback_frame = ttk.LabelFrame(root, text="UNDO / ROLLBACK", padding=12)
        rollback_frame.pack(fill="x", pady=(0, 10))
        rollback_frame.columnconfigure(1, weight=1)
        ttk.Label(rollback_frame, text="Previously exported Excel / CSV").grid(row=0, column=0, sticky="w")
        ttk.Entry(rollback_frame, textvariable=self.rollback_path).grid(row=0, column=1, sticky="ew", padx=8)
        ttk.Button(rollback_frame, text="Browse...", command=self.browse_rollback).grid(row=0, column=2)
        ttk.Button(rollback_frame, text="VALIDATE & PREVIEW ROLLBACK", style="Primary.TButton", command=self.validate_rollback).grid(row=1, column=0, sticky="w", pady=(10, 0))
        self.rollback_button = ttk.Button(rollback_frame, text="UNDO LAST RENAME", style="Primary.TButton", command=self.confirm_and_rollback, state="disabled")
        self.rollback_button.grid(row=1, column=1, sticky="w", padx=(8, 0), pady=(10, 0))
        ttk.Label(rollback_frame, text="Rollback reads only Column B and uses the stored rename transaction for paths and current names.", foreground="#666").grid(row=2, column=0, columnspan=3, sticky="w", pady=(7, 0))

        summary_frame = ttk.LabelFrame(root, text="VALIDATION SUMMARY", padding=12)
        summary_frame.pack(fill="x", pady=(0, 10))
        self.summary_labels: dict[str, tk.StringVar] = {}
        summary_names = [("Total Records", "total"), ("Ready", "ready"), ("No Change", "no_change"), ("Not Found", "not_found"), ("Conflicts", "conflicts"), ("Invalid Names", "invalid_names"), ("Errors", "errors")]
        for i, (label, key) in enumerate(summary_names):
            cell = ttk.Frame(summary_frame)
            cell.grid(row=0, column=i, padx=7, sticky="w")
            ttk.Label(cell, text=label).pack(anchor="w")
            var = tk.StringVar(value="0")
            self.summary_labels[key] = var
            ttk.Label(cell, textvariable=var, style="Summary.TLabel").pack(anchor="w")

        preview_frame = ttk.LabelFrame(root, text="RENAME / ROLLBACK PREVIEW", padding=10)
        preview_frame.pack(fill="x", pady=(0, 10))
        preview_actions = ttk.Frame(preview_frame)
        preview_actions.pack(fill="x")
        self.preview_button = ttk.Button(preview_actions, text="OPEN PREVIEW", command=self.open_preview, state="disabled")
        self.preview_button.pack(side="left")
        ttk.Label(preview_actions, text="Detailed review opens in a separate resizable window with independent scrolling and sortable headers.", foreground="#666").pack(side="left", padx=(10, 0))

        actions = ttk.Frame(root)
        actions.pack(fill="x", pady=(0, 0))
        self.rename_button = ttk.Button(actions, text="RENAME FILES", style="Primary.TButton", command=self.confirm_and_rename, state="disabled")
        self.rename_button.pack(side="left")
        ttk.Label(actions, textvariable=self.status_var, foreground="#555").pack(side="left", padx=(14, 0))

    def _on_mousewheel(self, event):
        if getattr(self, "_main_scroll_canvas", None) is None:
            return
        try:
            self._main_scroll_canvas.yview_scroll(int(-event.delta / 120), "units")
        except tk.TclError:
            pass

    def _setup_drag_drop(self):
        if not DND_FILES:
            self.drop_hint.configure(text="  drag and drop unavailable")
            return
        for target in (self.folder_list,):
            target.drop_target_register(DND_FILES)
            target.dnd_bind("<<Drop>>", self._on_folder_drop)

    def _on_folder_drop(self, event):
        try:
            paths = self.tk.splitlist(event.data)
        except tk.TclError:
            paths = [event.data]
        added = 0
        for raw in paths:
            path = Path(raw).resolve()
            if path.is_dir() and str(path) not in self.selected_folders:
                self.selected_folders.append(str(path))
                self.folder_list.insert("end", str(path))
                added += 1
        self.folder_count.configure(text=str(len(self.selected_folders)))
        if added:
            self.status_var.set(f"Added {added} folder(s) by drag and drop.")
        elif paths:
            self.status_var.set("No new valid folders were added.")

    def _set_window_icon(self):
        try:
            icon_path = self._resource_path("assets", "File_Renaming_Utility.ico")
            if sys.platform.startswith("win"):
                self.iconbitmap(str(icon_path))
            self._window_icon_image = tk.PhotoImage(file=str(self._resource_path("assets", "File_Renaming_Utility-Logo.png")))
            self.iconphoto(True, self._window_icon_image)
        except (tk.TclError, OSError):
            pass

    def open_help(self):
        """Open the bundled HTML user manual in the default browser."""
        import webbrowser
        help_path = self._resource_path("docs", "manual.html")
        if not help_path.exists():
            messagebox.showerror(APP_TITLE, "The Help manual could not be found.\n\nPlease rebuild the application using build_windows.bat from the complete project bundle.")
            return
        try:
            webbrowser.open(help_path.as_uri(), new=2)
        except Exception as exc:
            messagebox.showerror(APP_TITLE, f"Could not open the Help manual.\n\n{exc}")

    def show_about(self):
        dialog = tk.Toplevel(self)
        dialog.title(f"About {APP_TITLE}")
        dialog.transient(self)
        dialog.resizable(False, False)
        width, height = 460, 390
        self.update_idletasks()
        x = self.winfo_rootx() + max((self.winfo_width() - width) // 2, 0)
        y = self.winfo_rooty() + max((self.winfo_height() - height) // 2, 0)
        dialog.geometry(f"{width}x{height}+{x}+{y}")

        outer = ttk.Frame(dialog, padding=16)
        outer.pack(fill="both", expand=True)
        logo_path = self._resource_path("assets", "File_Renaming_Utility-Logo.png")
        try:
            logo = tk.PhotoImage(file=str(logo_path))
            dialog._about_logo = logo
            ttk.Label(outer, image=logo).pack(pady=(0, 12))
        except tk.TclError:
            ttk.Label(outer, text=APP_TITLE, font=("Segoe UI", 18, "bold"), anchor="center").pack(pady=(20, 24))

        ttk.Label(outer, text=f"{APP_TITLE}  {APP_VERSION}", font=("Segoe UI", 15, "bold"), anchor="center").pack(fill="x")
        ttk.Label(outer, text=APP_COPYRIGHT, font=("Segoe UI", 10), anchor="center").pack(fill="x", pady=(7, 12))
        ttk.Button(outer, text="Close", command=dialog.destroy).pack(pady=(0, 2))
        dialog.grab_set()
        dialog.focus_set()
        dialog.protocol("WM_DELETE_WINDOW", dialog.destroy)

    @staticmethod
    def _resource_path(*parts: str) -> Path:
        base = Path(getattr(__import__("sys"), "_MEIPASS", Path(__file__).resolve().parents[1]))
        return base.joinpath(*parts)

    def _add_folder_path(self, folder: str) -> bool:
        path = str(Path(folder).resolve())
        if not Path(path).is_dir() or path in self.selected_folders:
            return False
        self.selected_folders.append(path)
        self.folder_list.insert("end", path)
        self.folder_count.configure(text=str(len(self.selected_folders)))
        return True

    def add_folder(self):
        folder = filedialog.askdirectory(title="Select a main folder")
        if folder:
            self._add_folder_path(folder)

    def remove_folder(self):
        selections = list(self.folder_list.curselection())
        for index in reversed(selections):
            self.folder_list.delete(index)
            self.selected_folders.pop(index)
        self.folder_count.configure(text=str(len(self.selected_folders)))

    def clear_folders(self):
        self.selected_folders.clear()
        self.folder_list.delete(0, "end")
        self.folder_count.configure(text="0")

    def export_files(self):
        if not self.selected_folders:
            messagebox.showwarning(APP_TITLE, "Please add at least one main folder.")
            return
        initialdir = self.selected_folders[0] if Path(self.selected_folders[0]).is_dir() else None
        path = filedialog.asksaveasfilename(
            title="Save file list",
            initialdir=initialdir,
            initialfile="File_Renaming_List.xlsx",
            defaultextension=".xlsx",
            filetypes=[("Excel Workbook (*.xlsx)", "*.xlsx"), ("CSV (*.csv)", "*.csv")],
        )
        if not path:
            return
        suffix = Path(path).suffix.casefold()
        if suffix not in {".xlsx", ".csv"}:
            path = str(Path(path).with_suffix(".xlsx"))
            suffix = ".xlsx"
        self.status_var.set("Scanning folders...")
        self.update_idletasks()
        try:
            rows = scan_folders(self.selected_folders)
            if suffix == ".xlsx":
                export_xlsx(rows, path)
                export_format = "Excel (.xlsx)"
            else:
                export_csv(rows, path)
                export_format = "CSV"
            self.status_var.set(f"Exported {len(rows):,} file records.")
            messagebox.showinfo(APP_TITLE, f"Export completed.\n\nFiles exported: {len(rows):,}\nFormat: {export_format}\nSaved to:\n{path}")
        except Exception as exc:
            self.status_var.set("Export failed.")
            messagebox.showerror(APP_TITLE, f"Export failed.\n\n{exc}")

    def browse_import(self):
        path = filedialog.askopenfilename(
            title="Select exported Excel/CSV file",
            filetypes=[("Excel Workbook", "*.xlsx"), ("CSV", "*.csv"), ("All Files", "*.*")],
        )
        if path:
            self.import_path.set(path)
            self.rename_button.configure(state="disabled")
            self.clear_preview()

    def clear_preview(self):
        for var in self.summary_labels.values():
            var.set("0")
        self.validation_results = []
        self.validation_summary = None
        self.preview_results = []
        self.preview_button.configure(state="disabled")
        if self.preview_window is not None and self.preview_window.winfo_exists():
            self.preview_window.destroy()
        self.preview_window = None
        self.preview_tree = None

    def validate_import(self):
        path = self.import_path.get().strip()
        if not path:
            messagebox.showwarning(APP_TITLE, "Please select an Excel or CSV file.")
            return
        self.status_var.set("Reading and validating records...")
        self.update_idletasks()
        try:
            self.rollback_results = []
            self.rollback_transaction_path = None
            self.rollback_transaction_data = None
            records = read_import_file(path)
            changed = changed_extension_records(records)
            if changed:
                answer = messagebox.askyesno(
                    APP_TITLE,
                    "File extension has been modified in Column D.\n\n"
                    f"{len(changed):,} record(s) are affected.\n\n"
                    "Do you want to continue using the original file extension and process the file name only?",
                )
                if not answer:
                    messagebox.showinfo(APP_TITLE, "File extension has been modified in Column D. Extension changes are not supported.")
                    self.status_var.set("Validation cancelled because of extension changes.")
                    self.rename_button.configure(state="disabled")
                    return
                records = normalize_records_to_original_extension(records)

            results, summary = validate_records(records)
            self.validation_results = results
            self.validation_summary = summary
            self._populate_preview()
            self.rename_button.configure(state="normal" if summary.can_rename else "disabled")
            self.status_var.set("Validation completed.")
            if not summary.can_rename:
                messagebox.showwarning(APP_TITLE, "Critical validation issues exist. Resolve them in the source file and validate again. Rename is disabled until the critical errors are cleared.")
        except Exception as exc:
            self.status_var.set("Validation failed.")
            self.rename_button.configure(state="disabled")
            messagebox.showerror(APP_TITLE, f"Could not validate the import file.\n\n{exc}")

    def open_preview(self):
        results = self.rollback_results if self.rollback_results else self.validation_results
        if not results:
            messagebox.showinfo(APP_TITLE, "There is no validation or rollback preview to display yet.")
            return
        if self.preview_window is not None and self.preview_window.winfo_exists():
            self.preview_window.deiconify()
            self.preview_window.lift()
            self.preview_window.focus_force()
            return

        dialog = tk.Toplevel(self)
        dialog.title(f"{APP_TITLE} - Rename / Rollback Preview")
        dialog.minsize(900, 420)
        screen_w = self.winfo_screenwidth()
        screen_h = self.winfo_screenheight()
        width = min(1450, max(900, screen_w - 100))
        height = min(760, max(420, screen_h - 160))
        x = max((screen_w - width) // 2, 0)
        y = max((screen_h - height) // 2, 0)
        dialog.geometry(f"{width}x{height}+{x}+{y}")
        dialog.transient(self)

        outer = ttk.Frame(dialog, padding=10)
        outer.pack(fill="both", expand=True)
        info = ttk.Frame(outer)
        info.pack(fill="x", pady=(0, 8))
        title = "Rollback Preview" if self.rollback_results else "Rename Preview"
        ttk.Label(info, text=title, font=("Segoe UI", 12, "bold")).pack(side="left")
        ttk.Label(info, text=f"  {len(results):,} record(s)", foreground="#666").pack(side="left")

        # Use a dedicated grid-managed table frame. The parent `outer` uses
        # pack for the title area and Close button, so mixing grid and pack
        # directly in the same parent would leave the preview blank.
        table_frame = ttk.Frame(outer)
        table_frame.pack(fill="both", expand=True)
        table_frame.rowconfigure(0, weight=1)
        table_frame.columnconfigure(0, weight=1)

        columns = ("status", "current", "new", "path", "message")
        tree = ttk.Treeview(table_frame, columns=columns, show="headings")
        headings = {"status": "Status", "current": "Current / Original File", "new": "New / Renamed File", "path": "File Path", "message": "Message"}
        widths = {"status": 120, "current": 310, "new": 310, "path": 520, "message": 520}
        for col in columns:
            tree.heading(col, text=headings[col], command=lambda c=col: self._sort_preview_tree(c))
            tree.column(col, width=widths[col], anchor="w")
        scroll_y = ttk.Scrollbar(table_frame, orient="vertical", command=tree.yview)
        scroll_x = ttk.Scrollbar(table_frame, orient="horizontal", command=tree.xview)
        tree.configure(yscrollcommand=scroll_y.set, xscrollcommand=scroll_x.set)
        tree.grid(row=0, column=0, sticky="nsew")
        scroll_y.grid(row=0, column=1, sticky="ns")
        scroll_x.grid(row=1, column=0, sticky="ew")

        tree.tag_configure("ready", foreground="#006100")
        tree.tag_configure("no_change", foreground="#555555")
        tree.tag_configure("not_found", foreground="#9C6500")
        tree.tag_configure("conflict", foreground="#9C0006")
        tree.tag_configure("invalid_name", foreground="#9C0006")
        tree.tag_configure("error", foreground="#9C0006")
        self.preview_window = dialog
        self.preview_tree = tree
        self.preview_results = list(results)
        self.preview_sort_reverse = {}
        self._populate_preview_tree()

        ttk.Button(outer, text="Close", command=dialog.destroy).grid(row=3, column=0, sticky="e", pady=(8, 0))
        dialog.protocol("WM_DELETE_WINDOW", dialog.destroy)
        dialog.bind("<Destroy>", self._preview_destroyed, add="+")
        dialog.focus_force()

    def _preview_destroyed(self, event):
        if event.widget is self.preview_window:
            self.preview_window = None
            self.preview_tree = None

    def _populate_preview_tree(self):
        tree = self.preview_tree
        if tree is None or not tree.winfo_exists():
            return
        for item in tree.get_children():
            tree.delete(item)
        for result in self.preview_results:
            tags = (result.status.value.casefold().replace(" ", "_"),)
            tree.insert("", "end", values=(
                result.status.value,
                result.record.source_full_filename,
                result.record.target_full_filename,
                result.record.file_path,
                result.message,
            ), tags=tags)
        self._update_preview_headings()

    def clean_names(self):
        path = self.import_path.get().strip()
        if not path:
            messagebox.showwarning(APP_TITLE, "Please select an Excel or CSV file first.")
            return
        try:
            cleaned_path, stats = clean_import_file(path)
            self.import_path.set(cleaned_path)
            self.validation_results = []
            self.validation_summary = None
            self.rollback_results = []
            self.rollback_transaction_path = None
            self.rollback_transaction_data = None
            self.preview_results = []
            self.clear_preview()
            duplicate_count = len(stats.get("duplicates", []))
            self.status_var.set(f"Cleaned {stats['changed']:,} file name(s).")
            duplicate_text = "\nPotential duplicate names were found after cleanup. Validate the cleaned file to review them." if duplicate_count else ""
            messagebox.showinfo(
                APP_TITLE,
                f"File-name cleanup completed.\n\nChanged: {stats['changed']:,}\nAlready clean: {stats['unchanged']:,}\nSaved to:\n{cleaned_path}{duplicate_text}",
            )
        except Exception as exc:
            messagebox.showerror(APP_TITLE, f"Could not clean file names.\n\n{exc}")

    def _update_preview_headings(self, active_col: str | None = None):
        if self.preview_tree is None or not self.preview_tree.winfo_exists():
            return
        headings = {"status": "Status", "current": "Current / Original File", "new": "New / Renamed File", "path": "File Path", "message": "Message"}
        for key, text in headings.items():
            suffix = ""
            if key == active_col:
                suffix = "  Z-A" if self.preview_sort_reverse.get(key, False) else "  A-Z"
            self.preview_tree.heading(key, text=text + suffix)

    def _sort_preview_tree(self, col: str):
        if self.preview_tree is None or not self.preview_tree.winfo_exists():
            return
        reverse = not self.preview_sort_reverse.get(col, False)
        self.preview_sort_reverse[col] = reverse
        index = {"status": 0, "current": 1, "new": 2, "path": 3, "message": 4}[col]
        self.preview_results.sort(key=lambda result: str((
            result.status.value,
            result.record.source_full_filename,
            result.record.target_full_filename,
            result.record.file_path,
            result.message,
        )[index]).casefold(), reverse=reverse)
        self._populate_preview_tree()
        self._update_preview_headings(col)

    def _populate_preview(self, results=None):
        if results is None:
            summary = self.validation_summary
            results = self.validation_results
            self.preview_results = list(results)
            self.rollback_results = []
        else:
            summary = None
            self.preview_results = list(results)
        if summary:
            for key in self.summary_labels:
                self.summary_labels[key].set(str(getattr(summary, key)))
        self.preview_button.configure(state="normal" if results else "disabled")
        if self.preview_window is not None and self.preview_window.winfo_exists():
            self._populate_preview_tree()

    def confirm_and_rename(self):
        summary = self.validation_summary
        if not summary or not summary.can_rename:
            messagebox.showwarning(APP_TITLE, "Rename is not available until validation passes without critical errors.")
            return
        answer = messagebox.askyesno(
            APP_TITLE,
            f"Rename {summary.ready:,} file(s) in their existing folders?\n\nNo files will be moved, copied, or deleted.",
            icon="warning",
        )
        if not answer:
            return
        self.status_var.set("Renaming files...")
        self.update_idletasks()
        try:
            report = rename_files(self.validation_results)
            preferred = "xlsx" if Path(self.import_path.get()).suffix.casefold() == ".xlsx" else "csv"
            report_path = save_report(report, str(Path(self.import_path.get()).parent), preferred)
            transaction_path = save_transaction(self.import_path.get(), report, str(Path(self.import_path.get()).parent))
            self.validation_results = report.results
            self._populate_preview()
            self.rename_button.configure(state="disabled")
            self.status_var.set("Rename operation completed.")
            tx_text = f"\nTransaction saved to:\n{transaction_path}" if transaction_path else ""
            messagebox.showinfo(
                APP_TITLE,
                f"Rename completed.\n\nSuccessfully renamed: {report.successful:,}\nNo Change: {report.no_change:,}\nConflicts: {report.conflicts:,}\nInvalid Names: {report.invalid_names:,}\nFailed: {report.failed:,}\n\nReport saved to:\n{report_path}{tx_text}",
            )
        except Exception as exc:
            self.status_var.set("Rename operation failed.")
            messagebox.showerror(APP_TITLE, f"Rename operation failed.\n\n{exc}")

    def browse_rollback(self):
        path = filedialog.askopenfilename(
            title="Select Excel/CSV used for the rename operation",
            filetypes=[("Excel Workbook", "*.xlsx"), ("CSV", "*.csv"), ("All Files", "*.*")],
        )
        if path:
            self.rollback_path.set(path)
            self.rollback_button.configure(state="disabled")
            self.rollback_results = []
            self.rollback_transaction_path = None
            self.rollback_transaction_data = None

    def validate_rollback(self):
        path = self.rollback_path.get().strip()
        if not path:
            messagebox.showwarning(APP_TITLE, "Please select the Excel or CSV file used for the rename operation.")
            return
        try:
            transaction = find_latest_transaction(path)
            if not transaction:
                messagebox.showerror(APP_TITLE, "No available rename transaction was found for this Excel/CSV file.\n\nRollback is available only for a rename operation completed by File Renaming Utility 1.2.")
                self.rollback_button.configure(state="disabled")
                return
            tx_path, tx_data = transaction
            results = rollback_records(path, tx_path, tx_data)
            self.rollback_transaction_path = tx_path
            self.rollback_transaction_data = tx_data
            self.rollback_results = results
            self._populate_preview(results=results)
            ready = sum(r.status == ValidationStatus.READY for r in results)
            blocked = len(results) - ready
            self.rollback_button.configure(state="normal" if ready > 0 and blocked == 0 else "disabled")
            self.status_var.set(f"Rollback validation completed: {ready:,} ready, {blocked:,} blocked.")
            if blocked:
                messagebox.showwarning(APP_TITLE, "Critical rollback issues exist. Resolve them before Undo / Rollback is enabled.")
        except Exception as exc:
            self.rollback_button.configure(state="disabled")
            messagebox.showerror(APP_TITLE, f"Could not validate the rollback.\n\n{exc}")

    def confirm_and_rollback(self):
        if not self.rollback_results or not self.rollback_transaction_path or not self.rollback_transaction_data:
            return
        ready = sum(r.status == ValidationStatus.READY for r in self.rollback_results)
        answer = messagebox.askyesno(
            APP_TITLE,
            f"Undo the last rename for {ready:,} file(s)?\n\nFiles will be restored to their original names in their existing folders.",
            icon="warning",
        )
        if not answer:
            return
        try:
            self.status_var.set("Rolling back files...")
            self.update_idletasks()
            report = execute_rollback(self.rollback_results)
            preferred = "xlsx" if Path(self.rollback_path.get()).suffix.casefold() == ".xlsx" else "csv"
            report_path = save_report(report, str(Path(self.rollback_path.get()).parent), preferred, prefix="File_Rollback_Report")
            if report.successful == len([r for r in self.rollback_results if r.status == ValidationStatus.READY]):
                mark_rolled_back(self.rollback_transaction_path, self.rollback_transaction_data)
            self._populate_preview(results=report.results)
            self.rollback_button.configure(state="disabled")
            self.status_var.set("Rollback completed.")
            messagebox.showinfo(APP_TITLE, f"Rollback completed.\n\nSuccessfully restored: {report.successful:,}\nFailed: {report.failed:,}\nConflicts: {report.conflicts:,}\nNot Found: {sum(r.status == ValidationStatus.NOT_FOUND for r in report.results):,}\n\nReport saved to:\n{report_path}")
        except Exception as exc:
            self.status_var.set("Rollback failed.")
            messagebox.showerror(APP_TITLE, f"Rollback failed.\n\n{exc}")


def run() -> None:
    app = Application()
    app.mainloop()
