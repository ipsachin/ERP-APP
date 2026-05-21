from __future__ import annotations

from fastapi import APIRouter, Depends

from ..context import AppContext, get_context
from ..serializers import ok


router = APIRouter(prefix="/api/tools", tags=["tools"])


@router.get("/search")
def global_search(query: str = "", ctx: AppContext = Depends(get_context)) -> dict:
    search = getattr(ctx.services.tools, "global_search", None)
    if callable(search):
        return ok(search(query))
    results = []
    for sheet in ("Parts", "Modules", "Products", "Projects", "WorkOrders"):
        rows = ctx.repo.list_dicts(sheet)
        q = query.lower()
        for row in rows:
            text = " ".join(str(value or "") for value in row.values()).lower()
            if not q or q in text:
                results.append({"sheet": sheet, "row": row})
    return ok(results[:200])


@router.get("/saved-filters")
def saved_filters(ctx: AppContext = Depends(get_context)) -> dict:
    return ok(ctx.services.tools.list_saved_filters())

