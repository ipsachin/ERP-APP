from __future__ import annotations

from fastapi import APIRouter, Depends

from ..context import AppContext, get_context
from ..schemas import PartPayload
from ..serializers import ok


router = APIRouter(prefix="/api/parts", tags=["parts"])


@router.get("")
def list_parts(search: str = "", ctx: AppContext = Depends(get_context)) -> dict:
    service = ctx.services.modules
    if hasattr(service, "list_parts"):
        return ok(service.list_parts(search))
    return ok(ctx.repo.search_dicts("Parts", search) if hasattr(ctx.repo, "search_dicts") else ctx.repo.list_dicts("Parts"))


@router.post("")
def create_part(payload: PartPayload, ctx: AppContext = Depends(get_context)) -> dict:
    component_id = ctx.services.modules.add_part(
        component_name=payload.part_name,
        qty=payload.qty,
        soh_qty=payload.soh_qty,
        preferred_supplier=payload.preferred_supplier,
        lead_time_days=payload.lead_time_days,
        part_number=payload.part_number,
        notes=f"UnitPrice={payload.unit_price} | {payload.notes}".strip(" |"),
    )
    return ok(ctx.services.modules.get_part(component_id))

@router.get("/{component_id}")
def get_part(component_id: str, ctx: AppContext = Depends(get_context)) -> dict:
    return ok(ctx.services.modules.get_part(component_id))

