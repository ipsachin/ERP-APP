from __future__ import annotations

from fastapi import APIRouter, Depends

from ..context import AppContext, get_context
from ..schemas import ProductPayload
from ..serializers import ok


router = APIRouter(prefix="/api/products", tags=["products"])


@router.get("")
def list_products(search: str = "", ctx: AppContext = Depends(get_context)) -> dict:
    return ok(ctx.services.products.list_products(search))


@router.post("")
def save_product(payload: ProductPayload, ctx: AppContext = Depends(get_context)) -> dict:
    product_code = ctx.services.products.create_or_update_product(**payload.model_dump())
    return ok(ctx.services.products.get_product_bundle(product_code))


@router.get("/{product_code}")
def get_product(product_code: str, ctx: AppContext = Depends(get_context)) -> dict:
    return ok(ctx.services.products.get_product_bundle(product_code))


@router.delete("/{product_code}")
def delete_product(product_code: str, ctx: AppContext = Depends(get_context)) -> dict:
    ctx.services.products.delete_product(product_code)
    return ok({"product_code": product_code})

