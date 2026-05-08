from __future__ import annotations

import sys
import threading
import time
from pathlib import Path
from typing import Callable

try:
    from PIL import Image, ImageTk
except ImportError:
    Image = None
    ImageTk = None

import tkinter as tk
from tkinter import ttk, messagebox, filedialog, simpledialog

from app_config import AppConfig
from app_logging import get_logger, log_exception
from storage import WorkbookManager
from services import ERPServiceHub
from reports import ReportService
from mailer import MailerService
from updater import AppUpdater

from ui_common import compact_widget_spacing, setup_ttk_styles
from ui_home import HomePage
from ui_modules import ModulePage
from ui_products import ProductPage
from ui_projects import ProjectPage
from ui_scheduler import SchedulerPage
from ui_dependencies import DependenciesPage
from ui_jobcards_board import JobCardsBoardPage
from ui_completed_jobs import CompletedJobsPage
from ui_parts import PartsPage


class ERPDesktopApp:
    def __init__(self, root: tk.Tk):
        self.root = root
        self._save_job = None
        self._last_seen_change_id = 0
        self._last_remote_change_check_ts = 0.0
        self.current_page_name = ""
        self.logger = get_logger()

        AppConfig.ensure_directories()
        self.workbook_manager = WorkbookManager()
        self.repo = self.workbook_manager.repo

        if self.workbook_manager.uses_online():
            backend_suffix = "Online"
        else:
            backend_suffix = "Local"
        self.root.title(f"{AppConfig.APP_TITLE} v{AppConfig.APP_VERSION} [{backend_suffix}]")
        self.root.geometry(f"{AppConfig.WINDOW_WIDTH}x{AppConfig.WINDOW_HEIGHT}")
        self.root.minsize(AppConfig.MIN_WIDTH, AppConfig.MIN_HEIGHT)

        setup_ttk_styles(self.root)

        # ----------------------------------------------------
        # Shared app state
        # ----------------------------------------------------
        self.selected_module_code = ""
        self.selected_product_code = ""
        self.selected_project_code = ""

        # ----------------------------------------------------
        # Core services
        # ----------------------------------------------------
        self.services = ERPServiceHub(self.repo)
        self.mailer = MailerService()
        self.reports = ReportService(self.services, self.mailer, app=self)
        self.updater = AppUpdater(self)

        # ----------------------------------------------------
        # Layout shell
        # ----------------------------------------------------
        initial_status = (
            f"Connected to {self.workbook_manager.workbook_path}"
            if not self.workbook_manager.uses_local()
            else "Ready. Create or open a workbook to begin."
        )
        self.status_var = tk.StringVar(value=initial_status)
        self.pages = {}
        self.page_classes = {}

        self._build_menu()
        self._build_shell()
        self._build_pages()
        compact_widget_spacing(self.page_container)
        self.root.protocol("WM_DELETE_WINDOW", self._handle_close)
        self.root.report_callback_exception = self._handle_tk_exception
        sys.excepthook = self._handle_unhandled_exception
        self._bind_global_shortcuts()

        self.show_page("home")
        self._initialize_change_tracking()
        self._schedule_startup_update_check()

    # ========================================================
    # Shell
    # ========================================================

    def _build_menu(self):
        menubar = tk.Menu(self.root)

        file_menu = tk.Menu(menubar, tearoff=0)
        file_menu.add_command(label="Global Search", command=self.show_global_search)
        file_menu.add_command(label="Saved Views", command=self.show_saved_filters)
        file_menu.add_command(label="Recent Activity", command=self.show_activity_feed)
        file_menu.add_command(label="Audit History", command=self.show_audit_history)
        file_menu.add_separator()
        file_menu.add_command(label="Check for Data Changes", command=self.check_for_data_changes)
        file_menu.add_command(label="Refresh Data", command=self.refresh_data_when_safe)
        file_menu.add_separator()
        file_menu.add_command(label="Export Table to CSV", command=self.export_table_csv)
        file_menu.add_command(label="Import Table from CSV", command=self.import_table_csv)
        file_menu.add_separator()
        file_menu.add_command(label="Check for Updates", command=lambda: self.check_for_updates(manual=True))
        file_menu.add_separator()
        file_menu.add_command(label="Exit", command=self.root.destroy)
        menubar.add_cascade(label="File", menu=file_menu)

        help_menu = tk.Menu(menubar, tearoff=0)
        help_menu.add_command(label="Health / Sync Status", command=self.show_health_panel)
        help_menu.add_command(label="Check for Updates", command=lambda: self.check_for_updates(manual=True))
        help_menu.add_command(
            label="About",
            command=lambda: messagebox.showinfo(
                "About",
                f"{AppConfig.APP_TITLE}\nVersion {AppConfig.APP_VERSION}",
            ),
        )
        menubar.add_cascade(label="Help", menu=help_menu)

        self.root.config(menu=menubar)
        self.menubar = menubar

    def _build_shell(self):
        self.topbar = ttk.Frame(self.root, padding=(14, 8), style="Topbar.TFrame")
        self.topbar.pack(fill="x")

        left = ttk.Frame(self.topbar, style="Topbar.TFrame")
        left.pack(side="left", fill="x", expand=True)

        self.top_logo_label = ttk.Label(left, style="TopTitle.TLabel")
        self.top_logo_label.pack(side="left", padx=(0, 10))
        self._load_top_logo()

        ttk.Label(
            left,
            text="Liquimech Project Management Suite",
            style="TopTitle.TLabel"
        ).pack(side="left")

        ttk.Frame(self.root, height=2, style="Surface.TFrame").pack(fill="x")

        status_frame = ttk.Frame(self.root, style="Status.TFrame")
        status_frame.pack(fill="x")

        self.status_bar = ttk.Label(
            status_frame,
            textvariable=self.status_var,
            style="Status.TLabel",
            anchor="w"
        )
        self.status_bar.pack(side="left", fill="x", expand=True)

        self.dirty_status_var = tk.StringVar(value="")
        self.dirty_status_label = ttk.Label(
            status_frame,
            textvariable=self.dirty_status_var,
            style="Status.TLabel",
            anchor="e",
        )
        self.dirty_status_label.pack(side="right")

        self.page_container = ttk.Frame(self.root, padding=(10, 10, 10, 8))
        self.page_container.pack(fill="both", expand=True)

    def _schedule_startup_update_check(self):
        if not AppConfig.ENABLE_STARTUP_UPDATE_CHECK:
            return
        self.root.after(2000, lambda: self.check_for_updates(manual=False))

    def _build_pages(self):
        page_classes = [
            ("home", HomePage),
            ("modules", ModulePage),
            ("products", ProductPage),
            ("projects", ProjectPage),
            ("jobcards", JobCardsBoardPage),
            ("scheduler", SchedulerPage),
            ("dependencies", DependenciesPage),
            ("completed_jobs", CompletedJobsPage),
            ("parts", PartsPage),
        ]

        self.page_classes = dict(page_classes)

    def _ensure_page(self, page_name: str):
        page = self.pages.get(page_name)
        if page is not None:
            return page

        page_cls = self.page_classes.get(page_name)
        if page_cls is None:
            raise ValueError(f"Unknown page: {page_name}")

        page = page_cls(self.page_container, self)
        page.place(relx=0, rely=0, relwidth=1, relheight=1)
        self.pages[page_name] = page
        return page

    def _load_top_logo(self):
        if Image is None or ImageTk is None:
            self.top_logo_label.config(text="")
            return

        possible_paths = [
            Path("logo.png"),
            Path("assets/logo.png"),
            Path("assets/liquimech_logo.png"),
        ]

        logo_path = None
        for p in possible_paths:
            if p.exists():
                logo_path = p
                break

        if not logo_path:
            self.top_logo_label.config(text="")
            return

        try:
            img = Image.open(logo_path)
            img = img.resize((40, 40))
            self.top_logo_photo = ImageTk.PhotoImage(img)
            self.top_logo_label.config(image=self.top_logo_photo, background=AppConfig.COLOR_TOPBAR)
        except Exception:
            self.top_logo_label.config(text="")

    # ========================================================
    # Navigation
    # ========================================================

    def show_page(self, page_name: str):
        if page_name not in self.page_classes:
            raise ValueError(f"Unknown page: {page_name}")

        if not self._confirm_can_leave_current_page(page_name):
            return

        page = self._ensure_page(page_name)
        page.tkraise()
        self.current_page_name = page_name

        try:
            if page.has_unsaved_changes():
                self.set_status("Unsaved edits on this page. Save or refresh when ready.")
                return
            self.refresh_repo_if_remote_changed()
            if page_name == "home":
                getattr(page, "show_loading", lambda _text: None)("Loading home...")
                page.refresh_page()
            else:
                if self.workbook_manager.has_workbook():
                    getattr(page, "show_loading", lambda _text: None)("Loading data...")
                    page.refresh_page()
        except Exception as exc:
            log_exception("Page refresh warning", exc)
            self.set_status(f"Page refresh warning: {exc}")
        finally:
            getattr(page, "hide_loading", lambda: None)()

    # ========================================================
    # Shared helpers
    # ========================================================

    def refresh_visible_pages(self):
        for name in ["home", "parts", "modules", "products", "projects", "jobcards", "completed_jobs", "scheduler", "dependencies"]:
            if name in self.pages and self.pages[name].winfo_ismapped():
                try:
                    if self.pages[name].has_unsaved_changes():
                        continue
                    self.pages[name].refresh_page()
                except Exception as exc:
                    log_exception(f"Visible page refresh failed for {name}", exc)

    def set_status(self, text: str):
        self.status_var.set(text)

    def update_dirty_indicator(self):
        page = self.active_page()
        if page is not None and page.has_unsaved_changes():
            self.dirty_status_var.set("Unsaved edits")
        else:
            self.dirty_status_var.set("")

    def check_for_updates(self, manual: bool = True):
        self.updater.check_for_updates(manual=manual)

    def require_workbook(self) -> bool:
        if not self.workbook_manager.has_workbook():
            return False
        return True

    def refresh_home_page(self):
        if "home" in self.pages:
            try:
                self.pages["home"].refresh_page()
            except Exception as exc:
                log_exception("Home refresh warning", exc)
                self.set_status(f"Home refresh warning: {exc}")

    def refresh_all_pages(self):
        for name, page in self.pages.items():
            try:
                if page.has_unsaved_changes():
                    continue
                page.refresh_page()
            except Exception as exc:
                log_exception(f"Page refresh failed for {name}", exc)

    def active_page(self):
        return self.pages.get(getattr(self, "current_page_name", ""))

    def _initialize_change_tracking(self):
        if not self.workbook_manager.uses_online():
            return
        try:
            getattr(self.repo, "prune_change_log", lambda _days=90: None)(
                getattr(AppConfig, "CHANGE_LOG_RETENTION_DAYS", 90)
            )
        except Exception as exc:
            log_exception("Change log pruning failed", exc)
        try:
            latest = getattr(self.repo, "get_latest_change_id", lambda: 0)()
            self._last_seen_change_id = int(latest or 0)
        except Exception as exc:
            log_exception("Initial change tracking failed", exc)
            self._last_seen_change_id = 0

    def check_for_data_changes(self):
        if not self.workbook_manager.uses_online():
            self.set_status("Data change checks are only used in online mode.")
            return False
        page = self.active_page()
        if page is not None and page.has_unsaved_changes():
            self.set_status("Save your edits before checking for remote data changes.")
            return True
        self.set_status("Checking for database changes...")
        self.run_background_task(
            "Check for data changes",
            self._check_for_data_changes_worker,
            on_error=lambda exc: self.set_status(f"Data change check warning: {exc}"),
            log_label="Data change check warning",
        )
        return True

    def _check_for_data_changes_worker(self):
        try:
            latest = int(getattr(self.repo, "get_latest_change_id", lambda: 0)() or 0)
        except Exception as exc:
            raise RuntimeError(str(exc)) from exc
        if latest <= self._last_seen_change_id:
            self.root.after(0, lambda: self.set_status("No newer database changes found."))
            return False
        self._reload_changed_online_sheets()
        self.root.after(0, lambda latest=latest: self._finish_data_refresh(latest, "Data refreshed from the latest database changes."))
        return True

    def _reload_changed_online_sheets(self) -> None:
        try:
            changes = getattr(self.repo, "list_changes_since", lambda _id: [])(self._last_seen_change_id)
            sheet_names = getattr(self.repo, "sheet_names_for_changes", lambda _changes: [])(changes)
        except Exception as exc:
            log_exception("Changed sheet lookup failed", exc)
            sheet_names = []
        if sheet_names:
            reload_sheets = getattr(self.repo, "reload_sheets", None)
            if reload_sheets is not None:
                reload_sheets(sheet_names)
            else:
                self.repo.reload_cache()
        else:
            self.repo.reload_cache()

    def _finish_data_refresh(self, latest: int, message: str):
        self.refresh_all_pages()
        self._last_seen_change_id = int(latest or self._last_seen_change_id)
        self.set_status(message)

    def refresh_repo_if_remote_changed(self):
        if not self.workbook_manager.uses_online():
            return False
        now = time.monotonic()
        min_interval = max(1, int(getattr(AppConfig, "ONLINE_CHANGE_CHECK_MIN_SECONDS", 15)))
        if now - self._last_remote_change_check_ts < min_interval:
            return False
        self._last_remote_change_check_ts = now
        try:
            latest = int(getattr(self.repo, "get_latest_change_id", lambda: 0)() or 0)
        except Exception:
            log_exception("Remote change check failed")
            return False
        if latest <= self._last_seen_change_id:
            return False
        self._reload_changed_online_sheets()
        self._last_seen_change_id = latest
        return True

    def refresh_data_when_safe(self):
        page = self.active_page()
        if page is not None and page.has_unsaved_changes():
            self.set_status("Unsaved edits on this page. Save before refreshing data.")
            return
        self.set_status("Refreshing data...")
        self.run_background_task(
            "Refresh data",
            self._refresh_data_worker,
            on_error=lambda exc: self.set_status(f"Data refresh warning: {exc}"),
            log_label="Data refresh warning",
        )

    def _refresh_data_worker(self):
        try:
            self.repo.reload_cache()
            latest = getattr(self.repo, "get_latest_change_id", lambda: self._last_seen_change_id)()
            self.root.after(0, lambda latest=latest: self._finish_data_refresh(latest, "Data refreshed."))
        except Exception as exc:
            raise RuntimeError(str(exc)) from exc

    def run_background_task(
        self,
        label: str,
        worker: Callable,
        on_success: Callable | None = None,
        on_error: Callable | None = None,
        log_label: str | None = None,
    ) -> threading.Thread:
        def _target():
            try:
                result = worker()
            except Exception as exc:
                log_exception(log_label or f"{label} failed", exc)
                self.root.after(0, lambda exc=exc: on_error(exc) if on_error else self.set_status(f"{label} failed: {exc}"))
            else:
                if on_success is not None:
                    self.root.after(0, lambda result=result: on_success(result))

        thread = threading.Thread(target=_target, daemon=True)
        thread.start()
        return thread

    def _bind_global_shortcuts(self):
        self.root.bind_all("<Control-s>", lambda _event: self._shortcut_save())
        self.root.bind_all("<Control-S>", lambda _event: self._shortcut_save())
        self.root.bind_all("<Control-f>", lambda _event: self.show_global_search())
        self.root.bind_all("<Control-F>", lambda _event: self.show_global_search())
        self.root.bind_all("<Control-r>", lambda _event: self.refresh_data_when_safe())
        self.root.bind_all("<Control-R>", lambda _event: self.refresh_data_when_safe())

    def _shortcut_save(self):
        page = self.active_page()
        if page is None:
            return "break"
        for method_name in ("save_module", "save_product", "save_project", "save_selected_part"):
            method = getattr(page, method_name, None)
            if callable(method):
                method()
                return "break"
        self.set_status("No save action is available on this page.")
        return "break"

    def note_local_data_saved(self):
        if not self.workbook_manager.uses_online():
            return
        try:
            latest = getattr(self.repo, "get_latest_change_id", lambda: self._last_seen_change_id)()
            self._last_seen_change_id = int(latest or self._last_seen_change_id)
        except Exception as exc:
            log_exception("Failed to note local data save", exc)

    def _confirm_can_leave_current_page(self, next_page_name: str) -> bool:
        if next_page_name == getattr(self, "current_page_name", ""):
            return True
        page = self.active_page()
        if page is None or not page.has_unsaved_changes():
            return True
        return messagebox.askyesno(
            "Unsaved Changes",
            "This page has unsaved edits. Leave this page and keep those edits in place for later?",
        )

    def _handle_tk_exception(self, exc_type, exc, tb):
        self.logger.exception("Unhandled Tk callback error", exc_info=(exc_type, exc, tb))
        self.set_status(f"Unexpected error: {exc}")

    def _handle_unhandled_exception(self, exc_type, exc, tb):
        self.logger.exception("Unhandled application error", exc_info=(exc_type, exc, tb))
        sys.__excepthook__(exc_type, exc, tb)

    # ========================================================
    # Workspace tools
    # ========================================================

    def _sheet_choice(self, title: str) -> str:
        labels = [f"{idx + 1}. {name}" for idx, name in enumerate(AppConfig.ALL_SHEETS)]
        choice = simpledialog.askinteger(
            title,
            "Choose a table:\n\n" + "\n".join(labels),
            minvalue=1,
            maxvalue=len(AppConfig.ALL_SHEETS),
        )
        return AppConfig.ALL_SHEETS[choice - 1] if choice else ""

    def show_global_search(self, initial_query: str = "", initial_sheet: str = ""):
        if not self.require_workbook():
            return
        dialog = tk.Toplevel(self.root)
        dialog.title("Global Search")
        dialog.geometry("980x520")
        dialog.transient(self.root)

        query_var = tk.StringVar(value=initial_query)
        sheet_var = tk.StringVar(value=initial_sheet)
        result_rows = []

        top = ttk.Frame(dialog, padding=10)
        top.pack(fill="x")
        ttk.Label(top, text="Search").pack(side="left")
        entry = ttk.Entry(top, textvariable=query_var, width=42)
        entry.pack(side="left", padx=8)
        ttk.Label(top, text="In").pack(side="left")
        ttk.Combobox(top, textvariable=sheet_var, values=[""] + list(AppConfig.ALL_SHEETS), state="readonly", width=24).pack(side="left", padx=8)

        cols = ("Type", "Key", "Title", "Context", "UpdatedOn")
        tree = ttk.Treeview(dialog, columns=cols, show="headings")
        for col, width in [("Type", 150), ("Key", 230), ("Title", 230), ("Context", 240), ("UpdatedOn", 140)]:
            tree.heading(col, text=col)
            tree.column(col, width=width, anchor="w")
        tree.pack(fill="both", expand=True, padx=10, pady=(0, 10))

        def run_search():
            nonlocal result_rows
            for item in tree.get_children():
                tree.delete(item)
            try:
                result_rows = self.services.tools.global_search(query_var.get(), sheet_name=sheet_var.get())
                for idx, row in enumerate(result_rows):
                    tree.insert("", "end", iid=str(idx), values=(row["Type"], row["Key"], row["Title"], row["Context"], row["UpdatedOn"]))
                self.set_status(f"Search found {len(result_rows)} result(s).")
            except Exception as exc:
                messagebox.showerror("Search Error", str(exc), parent=dialog)

        def selected_row():
            sel = tree.selection()
            return result_rows[int(sel[0])] if sel else None

        def open_selected():
            row = selected_row()
            if not row:
                return
            self._open_search_result(row)
            dialog.destroy()

        def show_audit():
            row = selected_row()
            if row:
                self.show_audit_history(row["Sheet"], row["Key"])

        def save_view():
            name = simpledialog.askstring("Save View", "View name:", parent=dialog)
            if not name:
                return
            try:
                self.services.tools.save_filter(name, query_var.get(), sheet_var.get())
                self.set_status(f"Saved view: {name}")
            except Exception as exc:
                messagebox.showerror("Save View Error", str(exc), parent=dialog)

        ttk.Button(top, text="Search", command=run_search, style="Primary.TButton").pack(side="left", padx=4)
        ttk.Button(top, text="Open", command=open_selected).pack(side="left", padx=4)
        ttk.Button(top, text="Audit", command=show_audit).pack(side="left", padx=4)
        ttk.Button(top, text="Save View", command=save_view).pack(side="left", padx=4)
        entry.bind("<Return>", lambda _e: run_search())
        tree.bind("<Double-1>", lambda _e: open_selected())
        entry.focus_set()
        if initial_query:
            run_search()

    def _open_search_result(self, row: dict):
        sheet = row.get("Sheet")
        key = row.get("Key", "")
        if sheet == AppConfig.SHEET_MODULES:
            self.open_module_page(key)
        elif sheet == AppConfig.SHEET_PRODUCTS:
            self.open_product_page(key)
        elif sheet == AppConfig.SHEET_PROJECTS:
            self.open_project_page(key)
        elif sheet == AppConfig.SHEET_PARTS:
            self.show_page("parts")
        elif sheet == AppConfig.SHEET_WORKORDERS:
            self.show_page("jobcards")
        else:
            self.show_page("home")

    def show_saved_filters(self):
        filters = self.services.tools.list_saved_filters()
        dialog = tk.Toplevel(self.root)
        dialog.title("Saved Views")
        dialog.geometry("760x380")
        dialog.transient(self.root)
        cols = ("Name", "Query", "Table", "UpdatedOn")
        tree = ttk.Treeview(dialog, columns=cols, show="headings")
        for col, width in [("Name", 180), ("Query", 260), ("Table", 170), ("UpdatedOn", 130)]:
            tree.heading(col, text=col)
            tree.column(col, width=width, anchor="w")
        tree.pack(fill="both", expand=True, padx=10, pady=10)
        for idx, row in enumerate(filters):
            tree.insert("", "end", iid=str(idx), values=(row.get("name", ""), row.get("query", ""), row.get("sheet", ""), row.get("updated_on", "")))

        btns = ttk.Frame(dialog, padding=(10, 0, 10, 10))
        btns.pack(fill="x")

        def open_filter():
            sel = tree.selection()
            if not sel:
                return
            row = filters[int(sel[0])]
            dialog.destroy()
            self.show_global_search(row.get("query", ""), row.get("sheet", ""))

        def delete_filter():
            sel = tree.selection()
            if not sel:
                return
            self.services.tools.delete_filter(filters[int(sel[0])].get("name", ""))
            dialog.destroy()
            self.show_saved_filters()

        ttk.Button(btns, text="Open View", command=open_filter, style="Primary.TButton").pack(side="left")
        ttk.Button(btns, text="Delete View", command=delete_filter).pack(side="left", padx=6)
        tree.bind("<Double-1>", lambda _e: open_filter())

    def show_audit_history(self, sheet_name: str = "", record_key: str = ""):
        if not sheet_name:
            sheet_name = self._sheet_choice("Audit History")
        if not sheet_name:
            return
        if not record_key:
            record_key = simpledialog.askstring("Audit History", "Record key:", parent=self.root) or ""
        rows = self.services.tools.audit_history(sheet_name, record_key)
        self._show_change_rows("Audit History", rows)

    def show_activity_feed(self):
        rows = self.services.tools.recent_activity()
        self._show_change_rows("Recent Database Activity", rows)

    def _show_change_rows(self, title: str, rows):
        dialog = tk.Toplevel(self.root)
        dialog.title(title)
        dialog.geometry("760x420")
        cols = ("ID", "Action", "Table", "Record", "ChangedAt")
        tree = ttk.Treeview(dialog, columns=cols, show="headings")
        for col, width in [("ID", 70), ("Action", 100), ("Table", 180), ("Record", 220), ("ChangedAt", 170)]:
            tree.heading(col, text=col)
            tree.column(col, width=width, anchor="w")
        tree.pack(fill="both", expand=True, padx=10, pady=10)
        for row in rows:
            tree.insert("", "end", values=(row.get("id", ""), row.get("action", ""), row.get("table_name", ""), row.get("record_key", ""), row.get("changed_at", "")))

    def export_table_csv(self):
        sheet_name = self._sheet_choice("Export Table")
        if not sheet_name:
            return
        path = filedialog.asksaveasfilename(title="Export CSV", defaultextension=".csv", filetypes=[("CSV", "*.csv")])
        if not path:
            return
        progress = self._show_progress_dialog("Export CSV", f"Exporting {sheet_name}...")
        self.run_background_task(
            "Export CSV",
            lambda: self.services.tools.export_sheet_csv(sheet_name, path),
            on_success=lambda count: self._finish_progress(progress, f"Exported {count} row(s) from {sheet_name}."),
            on_error=lambda exc: self._fail_progress(progress, "Export Error", exc),
        )

    def import_table_csv(self):
        sheet_name = self._sheet_choice("Import Table")
        if not sheet_name:
            return
        if not messagebox.askyesno("Import CSV", f"Import rows into {sheet_name}? Existing rows with the same key will be updated."):
            return
        path = filedialog.askopenfilename(title="Import CSV", filetypes=[("CSV", "*.csv")])
        if not path:
            return
        progress = self._show_progress_dialog("Import CSV", f"Importing rows into {sheet_name}...")

        def worker():
            count = self.services.tools.import_sheet_csv(sheet_name, path)
            self.repo.reload_cache()
            return count

        def finish(count):
            self.refresh_all_pages()
            self._finish_progress(progress, f"Imported {count} row(s) into {sheet_name}.")

        self.run_background_task(
            "Import CSV",
            worker,
            on_success=finish,
            on_error=lambda exc: self._fail_progress(progress, "Import Error", exc),
        )

    def _show_progress_dialog(self, title: str, text: str):
        dialog = tk.Toplevel(self.root)
        dialog.title(title)
        dialog.geometry("420x120")
        dialog.transient(self.root)
        dialog.resizable(False, False)
        ttk.Label(dialog, text=text, style="Title.TLabel").pack(anchor="w", padx=14, pady=(14, 8))
        bar = ttk.Progressbar(dialog, mode="indeterminate")
        bar.pack(fill="x", padx=14, pady=(0, 14))
        bar.start(12)
        dialog.protocol("WM_DELETE_WINDOW", lambda: None)
        return dialog

    def _finish_progress(self, dialog, message: str):
        if dialog.winfo_exists():
            dialog.destroy()
        self.set_status(message)

    def _fail_progress(self, dialog, title: str, exc: Exception):
        if dialog.winfo_exists():
            dialog.destroy()
        messagebox.showerror(title, str(exc))

    def show_health_panel(self):
        try:
            latest = getattr(self.repo, "get_latest_change_id", lambda: "")()
        except Exception as exc:
            latest = f"Unavailable: {exc}"
        label = getattr(self.repo, "connection_label", self.workbook_manager.workbook_path or "Local workbook")
        page = self.active_page()
        dirty = "Yes" if page is not None and page.has_unsaved_changes() else "No"
        health = {}
        health_getter = getattr(self.repo, "health_status", None)
        if callable(health_getter):
            health = health_getter()
        dialog = tk.Toplevel(self.root)
        dialog.title("Health / Sync Status")
        dialog.geometry("620x430")
        dialog.transient(self.root)
        wrap = ttk.Frame(dialog, padding=14)
        wrap.pack(fill="both", expand=True)
        ttk.Label(wrap, text="Health / Sync Status", style="Title.TLabel").pack(anchor="w", pady=(0, 10))

        sections = [
            ("Backend", [("Mode", getattr(self.repo, "backend_name", "local")), ("Connection", label), ("Active page", self.current_page_name or "home")]),
            ("Sync", [("Unsaved edits", dirty), ("Latest change ID", latest), ("Last seen change ID", self._last_seen_change_id)]),
            ("API Health", [("Status", health.get("status", "n/a")), ("Requests", health.get("requests", "n/a")), ("Failures", health.get("failures", "n/a")), ("Last latency", f"{health.get('last_latency_ms', 'n/a')} ms"), ("Last error", health.get("last_error", "") or "None")]),
            ("Logs", [("Log file", AppConfig.TEMP_DIR / "liquimech_erp.log")]),
        ]
        for title, rows in sections:
            box = ttk.LabelFrame(wrap, text=title, padding=8)
            box.pack(fill="x", pady=(0, 8))
            for row_idx, (key, value) in enumerate(rows):
                ttk.Label(box, text=f"{key}:").grid(row=row_idx, column=0, sticky="w", padx=(0, 8), pady=2)
                ttk.Label(box, text=str(value), wraplength=430).grid(row=row_idx, column=1, sticky="w", pady=2)
            box.columnconfigure(1, weight=1)
        ttk.Button(wrap, text="Close", command=dialog.destroy).pack(anchor="e")
        dialog.bind("<Escape>", lambda _event: dialog.destroy())

    # ========================================================
    # Cross-page shared selections
    # ========================================================

    def set_selected_module(self, module_code: str):
        self.selected_module_code = module_code or ""
        self.set_status(
            f"Selected module: {self.selected_module_code}"
            if self.selected_module_code else
            "Module selection cleared."
        )

    def set_selected_product(self, product_code: str):
        self.selected_product_code = product_code or ""
        self.set_status(
            f"Selected product: {self.selected_product_code}"
            if self.selected_product_code else
            "Product selection cleared."
        )

    def set_selected_project(self, project_code: str):
        self.selected_project_code = project_code or ""
        self.set_status(
            f"Selected project: {self.selected_project_code}"
            if self.selected_project_code else
            "Project selection cleared."
        )

    # ========================================================
    # Convenience hooks for later extensions
    # ========================================================

    def open_module_page(self, module_code: str):
        self.set_selected_module(module_code)
        self.show_page("modules")

    def open_product_page(self, product_code: str):
        self.set_selected_product(product_code)
        self.show_page("products")

    def open_project_page(self, project_code: str):
        self.set_selected_project(project_code)
        self.show_page("projects")

    def open_jobcards_page(self):
        self.show_page("jobcards")

    def schedule_save(self, delay_ms=800):
        if hasattr(self, "_save_job") and self._save_job:
            self.root.after_cancel(self._save_job)

        self._save_job = self.root.after(delay_ms, self.flush_save)

    def flush_save(self):
        try:
            if getattr(self.repo, "_dirty", False):
                self.repo.save_workbook()
        except Exception as exc:
            self.set_status(f"Save warning: {exc}")

    def _handle_close(self):
        if self._save_job:
            self.root.after_cancel(self._save_job)
            self._save_job = None
        self.flush_save()
        self.root.destroy()


# ============================================================
# Main launcher
# ============================================================

def main():
    root = tk.Tk()

    try:
        from ctypes import windll
        windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        pass

    app = ERPDesktopApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
