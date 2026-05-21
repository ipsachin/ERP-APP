# Liquimech ERP

Liquimech ERP is a React + TypeScript operational app backed by a FastAPI service layer. This branch treats the React app as the production implementation.

This README is living project documentation. Keep it focused on the current app architecture, run/deploy procedures, and maintenance notes. Do not use it as a chronological changelog; use commits, pull requests, release notes, or issues for history.

## Product Scope

The app manages the main records used across Liquimech projects:

- parts, suppliers, stock-on-hand, pricing, and lead-time data
- assemblies/modules, BOM records, tasks, and documents
- products composed from assemblies and direct parts
- live orders/projects, project tasks, blockers, schedules, and work orders
- completed jobs and operational reporting workflows
- global search, generic table inspection, and saved operational views

## Architecture

```text
React + TypeScript frontend
        ↓
FastAPI backend
        ↓
ERP API service / PostgREST by default
        ↓
PostgreSQL
```

The browser talks only to the FastAPI backend. FastAPI defaults to the ERP API service (`online` mode), with direct PostgreSQL and workbook modes available for controlled development or maintenance.

## Repository Map

| Path | Purpose |
| --- | --- |
| `next_app/frontend/` | React + TypeScript production UI. |
| `next_app/backend/` | FastAPI backend and route layer. |
| `services.py` | Existing Python domain service layer reused by the backend. |
| `storage.py` | Repository adapters for ERP API, PostgreSQL, and workbook modes. |
| `models.py` | Shared dataclass models. |
| `app_config.py` | Runtime constants, schema/header definitions, and workspace paths. |
| `db_config.py` | PostgreSQL connection settings and environment loading. |
| `sql/postgres_schema.sql` | PostgreSQL schema, indexes, document blob table, and change-log triggers. |
| `scripts/` | Migration, validation, API health, and repository smoke checks. |
| `main.py`, `ui_*.py` | Legacy Tk desktop implementation retained for reference and compatibility work. |

## Run Locally

Install Python dependencies into the existing repo virtualenv:

```bash
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
```

Install frontend dependencies:

```bash
cd next_app/frontend
npm install
```

Start the backend from the repository root:

```bash
.venv/bin/uvicorn next_app.backend.app.main:app --host 127.0.0.1 --port 8001
```

Start the frontend:

```bash
cd next_app/frontend
VITE_API_BASE_URL=http://127.0.0.1:8001 npm run dev -- --port 5173
```

Open:

```text
http://127.0.0.1:5173/
```

Backend health check:

```text
http://127.0.0.1:8001/api/health
```

## Backend Modes

The new app defaults to `online`.

| Mode | Use |
| --- | --- |
| `ERP_NEXT_DATA_BACKEND=online` | Default. FastAPI talks to the ERP/PostgREST API service via `ERP_API_BASE_URL` and `ERP_API_PREFIX`. |
| `ERP_NEXT_DATA_BACKEND=postgres` | FastAPI connects directly to PostgreSQL using `PGHOST`, `PGPORT`, `PGDATABASE`, `PGUSER`, `PGPASSWORD`, `PGSSLMODE`, and `PGSSLROOTCERT`. |
| `ERP_NEXT_DATA_BACKEND=local` | FastAPI uses the workbook repository for local/offline development. |

Example direct PostgreSQL run:

```bash
ERP_NEXT_DATA_BACKEND=postgres .venv/bin/uvicorn next_app.backend.app.main:app --host 127.0.0.1 --port 8001
```

## Development Protocol

This is the default protocol for this branch:

1. Build user-facing workflows in `next_app/frontend` with React and TypeScript.
2. Keep FastAPI as the only browser-facing backend boundary.
3. Use `ERP_NEXT_DATA_BACKEND=online` unless a task explicitly needs direct PostgreSQL or workbook mode.
4. Prefer typed FastAPI workflow endpoints over generic table routes for real user journeys.
5. Keep `/api/tables/{sheet_name}` as a bridge for inspection and parity checks, not the long-term UI contract.
6. Add concise developer comments where they explain boundaries, data-shape compromises, or reusable UI patterns.
7. Keep documentation current-state oriented. Do not turn READMEs into changelogs.

## Validation

Backend compile check:

```bash
python3 -m py_compile next_app/backend/app/*.py next_app/backend/app/routers/*.py
```

Frontend production build:

```bash
cd next_app/frontend
npm run build
```

Repository smoke test:

```bash
.venv/bin/python scripts/test_repository_smoke.py
```

