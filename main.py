from __future__ import annotations

import sys
import threading
import time
from pathlib import Path

try:
    from PIL import Image, ImageTk
except ImportError:
    Image = None
    ImageTk = None

import tkinter as tk
from tkinter import ttk, messagebox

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

        self.show_page("home")
        self._initialize_change_tracking()
        self._schedule_startup_update_check()

    # ========================================================
    # Shell
    # ========================================================

    def _build_menu(self):
        menubar = tk.Menu(self.root)

        file_menu = tk.Menu(menubar, tearoff=0)
        file_menu.add_command(label="Check for Data Changes", command=self.check_for_data_changes)
        file_menu.add_command(label="Refresh Data", command=self.refresh_data_when_safe)
        file_menu.add_separator()
        file_menu.add_command(label="Check for Updates", command=lambda: self.check_for_updates(manual=True))
        file_menu.add_separator()
        file_menu.add_command(label="Exit", command=self.root.destroy)
        menubar.add_cascade(label="File", menu=file_menu)

        help_menu = tk.Menu(menubar, tearoff=0)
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

        self.status_bar = ttk.Label(
            self.root,
            textvariable=self.status_var,
            style="Status.TLabel",
            anchor="w"
        )
        self.status_bar.pack(fill="x")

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
                page.refresh_page()
            else:
                if self.workbook_manager.has_workbook():
                    page.refresh_page()
        except Exception as exc:
            log_exception("Page refresh warning", exc)
            self.set_status(f"Page refresh warning: {exc}")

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
        threading.Thread(target=self._check_for_data_changes_worker, daemon=True).start()
        return True

    def _check_for_data_changes_worker(self):
        try:
            latest = int(getattr(self.repo, "get_latest_change_id", lambda: 0)() or 0)
        except Exception as exc:
            log_exception("Data change check warning", exc)
            self.root.after(0, lambda exc=exc: self.set_status(f"Data change check warning: {exc}"))
            return False
        if latest <= self._last_seen_change_id:
            self.root.after(0, lambda: self.set_status("No newer database changes found."))
            return False
        self.repo.reload_cache()
        getattr(self.repo, "prefetch_all", lambda: None)()
        self.root.after(0, lambda latest=latest: self._finish_data_refresh(latest, "Data refreshed from the latest database changes."))
        return True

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
        self.repo.reload_cache()
        self._last_seen_change_id = latest
        return True

    def refresh_data_when_safe(self):
        page = self.active_page()
        if page is not None and page.has_unsaved_changes():
            self.set_status("Unsaved edits on this page. Save before refreshing data.")
            return
        self.set_status("Refreshing data...")
        threading.Thread(target=self._refresh_data_worker, daemon=True).start()

    def _refresh_data_worker(self):
        try:
            self.repo.reload_cache()
            getattr(self.repo, "prefetch_all", lambda: None)()
            latest = getattr(self.repo, "get_latest_change_id", lambda: self._last_seen_change_id)()
            self.root.after(0, lambda latest=latest: self._finish_data_refresh(latest, "Data refreshed."))
        except Exception as exc:
            log_exception("Data refresh warning", exc)
            self.root.after(0, lambda exc=exc: self.set_status(f"Data refresh warning: {exc}"))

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
