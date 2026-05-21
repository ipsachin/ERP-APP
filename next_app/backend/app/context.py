from __future__ import annotations

import sys
import os
from functools import lru_cache
from pathlib import Path


REPO_ROOT = Path(__file__).resolve().parents[3]
if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))

from app_config import AppConfig
from storage import ApiRepository, ExcelRepository, PostgresRepository, WorkbookManager, load_project_env, norm_text
from services import ERPServiceHub


class AppContext:
    def __init__(self) -> None:
        load_project_env()
        AppConfig.ensure_directories()
        self.backend_name = norm_text(
            os.getenv("ERP_NEXT_DATA_BACKEND")
            or "online"
        ).lower()

        self.workbook_manager = None
        if self.backend_name == "postgres":
            self.repo = PostgresRepository()
        elif self.backend_name == "online":
            self.repo = ApiRepository()
        elif self.backend_name == "local":
            self.workbook_manager = WorkbookManager("local")
            self.repo = self.workbook_manager.repo
        else:
            raise ValueError("ERP_NEXT_DATA_BACKEND must be one of: postgres, online, local.")

        self.services = ERPServiceHub(self.repo)

    @property
    def connection_label(self) -> str:
        if hasattr(self.repo, "connection_label"):
            return self.repo.connection_label
        if self.workbook_manager is not None:
            return str(self.workbook_manager.workbook_path or "")
        return self.backend_name


@lru_cache(maxsize=1)
def get_context() -> AppContext:
    return AppContext()
