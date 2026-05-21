from __future__ import annotations

from fastapi import APIRouter, Depends

from ..context import AppContext, get_context
from ..schemas import ModulePayload
from ..serializers import ok


router = APIRouter(prefix="/api/modules", tags=["modules"])


@router.get("")
def list_modules(search: str = "", ctx: AppContext = Depends(get_context)) -> dict:
    return ok(ctx.services.modules.list_modules(search))


@router.post("")
def save_module(payload: ModulePayload, ctx: AppContext = Depends(get_context)) -> dict:
    module_code = ctx.services.modules.create_or_update_module(**payload.model_dump())
    return ok(ctx.services.modules.get_module_bundle(module_code))


@router.get("/{module_code}")
def get_module(module_code: str, ctx: AppContext = Depends(get_context)) -> dict:
    return ok(ctx.services.modules.get_module_bundle(module_code))


@router.delete("/{module_code}")
def delete_module(module_code: str, ctx: AppContext = Depends(get_context)) -> dict:
    ctx.services.modules.delete_module(module_code)
    return ok({"module_code": module_code})

