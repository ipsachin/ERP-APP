from __future__ import annotations

from fastapi import FastAPI
from fastapi.middleware.cors import CORSMiddleware

from .context import get_context
from .routers import modules, parts, products, projects, tables, tools
from .serializers import ok


app = FastAPI(
    title="Liquimech ERP API",
    version="0.1.0",
    description="FastAPI service layer for the Liquimech ERP reimplementation.",
)

app.add_middleware(
    CORSMiddleware,
    allow_origin_regex=r"http://(localhost|127\.0\.0\.1):\d+",
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

app.include_router(parts.router)
app.include_router(modules.router)
app.include_router(products.router)
app.include_router(projects.router)
app.include_router(tables.router)
app.include_router(tools.router)


@app.get("/api/health")
def health() -> dict:
    ctx = get_context()
    repo_health = getattr(ctx.repo, "health_status", lambda: {})()
    return ok(
        {
            "backend": ctx.backend_name,
            "connection": ctx.connection_label,
            "repo": repo_health,
        }
    )
