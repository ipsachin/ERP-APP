from __future__ import annotations

import tempfile
import sys
from pathlib import Path

ROOT_DIR = Path(__file__).resolve().parents[1]
if str(ROOT_DIR) not in sys.path:
    sys.path.insert(0, str(ROOT_DIR))

from app_config import AppConfig
from services import ModuleService
from storage import ApiRepository, ConcurrencyConflictError, ExcelRepository, WorkbookSchema


class FakeApiRepository(ApiRepository):
    def __init__(self):
        self.base_url = "http://example.test"
        self.api_prefix = ""
        self._sheet_cache = {}
        self._batch_depth = 0
        self._retry_count = 0
        self._retry_delay_seconds = 0.1
        self.requests = []

    def _request_json(self, method, path, payload=None, query=None, headers=None, timeout=30):
        self.requests.append(
            {
                "method": method,
                "path": path,
                "payload": payload,
                "query": query,
                "headers": headers,
                "timeout": timeout,
            }
        )
        if method == "GET":
            return []
        return [{"ok": True}]


def test_excel_repository_crud() -> None:
    with tempfile.TemporaryDirectory() as temp_dir:
        old_backups_dir = AppConfig.BACKUPS_DIR
        AppConfig.BACKUPS_DIR = Path(temp_dir) / "backups"
        workbook_path = Path(temp_dir) / "smoke.xlsx"
        try:
            WorkbookSchema.create_new_workbook(workbook_path)
            repo = ExcelRepository(str(workbook_path))

            now = "2026-01-01 00:00:00"
            repo.append_dict(
                AppConfig.SHEET_PARTS,
                {
                    "PartID": "PART-1",
                    "PartNumber": "PN-1",
                    "PartName": "Pump",
                    "UnitPrice": 12.5,
                    "LeadTimeDays": 4,
                    "CreatedOn": now,
                    "UpdatedOn": now,
                },
            )
            row = repo.find_row_by_key_name(AppConfig.SHEET_PARTS, "PartID", "PART-1")
            assert row is not None
            assert row["PartName"] == "Pump"

            updated = repo.update_row_by_key_name(
                AppConfig.SHEET_PARTS,
                "PartID",
                "PART-1",
                {"PartName": "Pump Assembly", "UpdatedOn": now},
            )
            assert updated is True
            row = repo.find_row_by_key_name(AppConfig.SHEET_PARTS, "PartID", "PART-1")
            assert row is not None
            assert row["PartName"] == "Pump Assembly"

            deleted = repo.delete_row_by_key_name(AppConfig.SHEET_PARTS, "PartID", "PART-1")
            assert deleted is True
            assert repo.find_row_by_key_name(AppConfig.SHEET_PARTS, "PartID", "PART-1") is None

            module_service = ModuleService(repo)
            module_code = module_service.create_or_update_module("Q1", "Mixer")
            loaded = repo.find_row_by_key_name(AppConfig.SHEET_MODULES, "ModuleCode", module_code)
            assert loaded is not None
            expected = loaded["UpdatedOn"]
            module_service.create_or_update_module(
                "Q1",
                "Mixer",
                description="Updated safely",
                existing_module_code=module_code,
                expected_updated_on=expected,
            )
            repo.update_row_by_key_name(
                AppConfig.SHEET_MODULES,
                "ModuleCode",
                module_code,
                {"Description": "External edit", "UpdatedOn": "2099-01-01 00:00:00"},
            )
            try:
                module_service.create_or_update_module(
                    "Q1",
                    "Mixer",
                    description="Stale update",
                    existing_module_code=module_code,
                    expected_updated_on=expected,
                )
            except ConcurrencyConflictError:
                pass
            else:
                raise AssertionError("Expected stale module update to conflict.")
        finally:
            AppConfig.BACKUPS_DIR = old_backups_dir


def test_api_repository_helpers() -> None:
    repo = ApiRepository.__new__(ApiRepository)

    assert repo._encode_filter_value(None) == "is.null"
    assert repo._encode_filter_value(2.5) == "eq.2.5"
    assert repo._encode_filter_value("ABC") == "eq.ABC"
    assert repo._encode_filter_value('A,B"C') == 'eq."A,B\\"C"'
    assert repo._encode_in_values(["A", 'B"C']) == 'in.("A","B\\"C")'

    changes = [
        {"table_name": "parts"},
        {"table_name": "project_tasks"},
        {"table_name": "parts"},
        {"table_name": "unknown"},
    ]
    assert repo.sheet_names_for_changes(changes) == [
        AppConfig.SHEET_PARTS,
        AppConfig.SHEET_PROJECT_TASKS,
    ]


def test_api_bulk_upsert_and_search_requests() -> None:
    repo = FakeApiRepository()
    rows = [
        {"PartID": "PART-1", "PartName": "Pump"},
        {"PartID": "PART-2", "PartName": "Valve"},
    ]
    assert repo.upsert_dicts(AppConfig.SHEET_PARTS, "PartID", rows) == 2
    assert repo.requests[-1]["method"] == "POST"
    assert repo.requests[-1]["path"] == "/parts"
    assert repo.requests[-1]["query"] == {"on_conflict": "part_id"}
    assert isinstance(repo.requests[-1]["payload"], list)

    repo.search_dicts(AppConfig.SHEET_PARTS, "pump", limit=5)
    request = repo.requests[-1]
    assert request["method"] == "GET"
    assert request["path"] == "/parts"
    assert request["query"]["limit"] == 5
    assert "or" in request["query"]


def test_api_conflict_and_filesystem_attachment_requests() -> None:
    repo = FakeApiRepository()
    original_request_json = repo._request_json

    def empty_patch(method, path, payload=None, query=None, headers=None, timeout=30):
        repo.requests.append(
            {
                "method": method,
                "path": path,
                "payload": payload,
                "query": query,
                "headers": headers,
                "timeout": timeout,
            }
        )
        return [] if method == "PATCH" else [{"PartID": "PART-1", "UpdatedOn": "newer"}]

    repo._request_json = empty_patch
    try:
        repo.update_row_by_key_name_if_unchanged(
            AppConfig.SHEET_PARTS,
            "PartID",
            "PART-1",
            {"PartName": "Changed", "UpdatedOn": "2026-01-02 00:00:00"},
            "2026-01-01 00:00:00",
        )
    except ConcurrencyConflictError:
        pass
    else:
        raise AssertionError("Expected concurrency conflict for empty PATCH result.")
    repo._request_json = original_request_json

    with tempfile.TemporaryDirectory() as temp_dir:
        old_storage_dir = AppConfig.ATTACHMENT_STORAGE_DIR
        AppConfig.ATTACHMENT_STORAGE_DIR = Path(temp_dir) / "attachments"
        src = Path(temp_dir) / "manual.txt"
        src.write_text("hello", encoding="utf-8")
        old_mode = __import__("os").environ.get("ERP_ATTACHMENT_STORAGE")
        __import__("os").environ["ERP_ATTACHMENT_STORAGE"] = "filesystem"
        try:
            ref = repo.save_document_blob(AppConfig.SHEET_DOCUMENTS, "DOC-1", "manual.txt", str(src))
        finally:
            AppConfig.ATTACHMENT_STORAGE_DIR = old_storage_dir
            if old_mode is None:
                __import__("os").environ.pop("ERP_ATTACHMENT_STORAGE", None)
            else:
                __import__("os").environ["ERP_ATTACHMENT_STORAGE"] = old_mode
        assert ref.startswith("db://")
        payload = repo.requests[-1]["payload"]
        assert payload["file_data"] == "\\x"
        assert payload["original_path"]


def main() -> None:
    test_excel_repository_crud()
    test_api_repository_helpers()
    test_api_bulk_upsert_and_search_requests()
    test_api_conflict_and_filesystem_attachment_requests()
    print("Repository smoke tests passed.")


if __name__ == "__main__":
    main()
