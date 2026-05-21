from __future__ import annotations

from fastapi import APIRouter, Depends, HTTPException

from app_config import AppConfig

from ..context import AppContext, get_context
from ..schemas import TablePatchPayload, TableUpsertPayload
from ..serializers import ok


router = APIRouter(prefix="/api/tables", tags=["tables"])


def _sheet_or_404(sheet_name: str) -> str:
    if sheet_name not in AppConfig.ALL_SHEETS:
        raise HTTPException(status_code=404, detail=f"Unknown table: {sheet_name}")
    return sheet_name


@router.get("")
def list_table_names() -> dict:
    return ok(AppConfig.ALL_SHEETS)


@router.get("/{sheet_name}")
def list_rows(sheet_name: str, ctx: AppContext = Depends(get_context)) -> dict:
    return ok(ctx.repo.list_dicts(_sheet_or_404(sheet_name)))


@router.post("/{sheet_name}")
def upsert_row(sheet_name: str, payload: TableUpsertPayload, ctx: AppContext = Depends(get_context)) -> dict:
    sheet = _sheet_or_404(sheet_name)
    status = ctx.repo.upsert_dict(sheet, payload.key_name, payload.row)
    return ok({"status": status})


@router.patch("/{sheet_name}")
def patch_row(sheet_name: str, payload: TablePatchPayload, ctx: AppContext = Depends(get_context)) -> dict:
    sheet = _sheet_or_404(sheet_name)
    updated = ctx.repo.update_row_by_key_name(sheet, payload.key_name, payload.key_value, payload.updates)
    return ok({"updated": updated})

