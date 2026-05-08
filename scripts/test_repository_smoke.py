from __future__ import annotations

import tempfile
import sys
from pathlib import Path

ROOT_DIR = Path(__file__).resolve().parents[1]
if str(ROOT_DIR) not in sys.path:
    sys.path.insert(0, str(ROOT_DIR))

from app_config import AppConfig
from storage import ApiRepository, ExcelRepository, WorkbookSchema


def test_excel_repository_crud() -> None:
    with tempfile.TemporaryDirectory() as temp_dir:
        workbook_path = Path(temp_dir) / "smoke.xlsx"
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


def main() -> None:
    test_excel_repository_crud()
    test_api_repository_helpers()
    print("Repository smoke tests passed.")


if __name__ == "__main__":
    main()
