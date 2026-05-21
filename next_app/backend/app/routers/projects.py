from __future__ import annotations

from fastapi import APIRouter, Depends

from ..context import AppContext, get_context
from ..schemas import ProjectPayload
from ..serializers import ok


router = APIRouter(prefix="/api/projects", tags=["projects"])


@router.get("")
def list_projects(search: str = "", ctx: AppContext = Depends(get_context)) -> dict:
    return ok(ctx.services.projects.list_projects(search))


@router.post("")
def save_project(payload: ProjectPayload, ctx: AppContext = Depends(get_context)) -> dict:
    project_code = ctx.services.projects.create_or_update_project(**payload.model_dump())
    return ok(ctx.services.projects.get_project_bundle(project_code))


@router.get("/{project_code}")
def get_project(project_code: str, ctx: AppContext = Depends(get_context)) -> dict:
    return ok(ctx.services.projects.get_project_bundle(project_code))


@router.delete("/{project_code}")
def delete_project(project_code: str, ctx: AppContext = Depends(get_context)) -> dict:
    ctx.services.projects.delete_project(project_code)
    return ok({"project_code": project_code})


@router.post("/{project_code}/attach-product/{product_code}")
def attach_product(project_code: str, product_code: str, ctx: AppContext = Depends(get_context)) -> dict:
    ctx.services.projects.attach_product(project_code, product_code)
    return ok(ctx.services.projects.get_project_bundle(project_code))

