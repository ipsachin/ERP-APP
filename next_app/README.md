# Liquimech ERP Next

`next_app` is the active React/FastAPI production path for Liquimech ERP.

Treat this README as living product and engineering documentation. Keep it current with how the app is run, deployed, structured, and extended. Do not use it as a chronological changelog; put history in commits, PR descriptions, release notes, or issue discussions.

## Product Scope

The app supports Liquimech's operational ERP workflows:

- parts, suppliers, stock-on-hand, lead time, and pricing data
- assemblies/modules, BOM records, tasks, and documents
- products composed from assemblies and direct parts
- live orders/projects, project tasks, work orders, blockers, and schedules
- generic table access while workflow-specific screens are expanded
- global search and saved operational views

The React UI is the default user experience for this branch. The legacy Tk app remains useful as reference behavior and compatibility context, but new UI work should land in `next_app` unless a task explicitly targets the desktop app.

## Architecture

```text
React + TypeScript frontend
        ↓
FastAPI application backend
        ↓
ERP API service / PostgREST by default
        ↓
PostgreSQL
```

The FastAPI backend defaults to `online`, meaning it talks to the existing ERP/PostgREST API service. Direct PostgreSQL and workbook modes are available for controlled development or maintenance workflows.

## Backend

From the repository root:

```bash
.venv/bin/uvicorn next_app.backend.app.main:app --host 127.0.0.1 --port 8001
```

The default mode is equivalent to:

```bash
ERP_NEXT_DATA_BACKEND=online .venv/bin/uvicorn next_app.backend.app.main:app --host 127.0.0.1 --port 8001
```

Backend modes:

- `ERP_NEXT_DATA_BACKEND=online`: use the existing ERP/PostgREST API service via `ERP_API_BASE_URL` and `ERP_API_PREFIX`.
- `ERP_NEXT_DATA_BACKEND=postgres`: connect directly to PostgreSQL using `PGHOST`, `PGPORT`, `PGDATABASE`, `PGUSER`, `PGPASSWORD`, `PGSSLMODE`, and `PGSSLROOTCERT`.
- `ERP_NEXT_DATA_BACKEND=local`: use the workbook repository for local/offline development.

Health check:

```text
http://127.0.0.1:8001/api/health
```

## Frontend

```bash
cd next_app/frontend
npm install
VITE_API_BASE_URL=http://127.0.0.1:8001 npm run dev -- --port 5173
```

Open:

```text
http://127.0.0.1:5173/
```

Production build check:

```bash
cd next_app/frontend
npm run build
```

## Development Protocol

This is the default protocol for `next_app` work going forward:

1. Build user-facing workflows in React/TypeScript first.
2. Keep FastAPI as the frontend's only backend boundary. The browser should not talk directly to PostgreSQL or PostgREST.
3. Use `ERP_NEXT_DATA_BACKEND=online` by default. Switch to `postgres` only for explicit direct-DB testing or maintenance.
4. Prefer typed workflow endpoints over generic table access when adding real screens.
5. Keep generic `/api/tables/{sheet_name}` access available as an operational bridge, not as the long-term UI contract.
6. Add concise developer comments where they explain an architectural boundary, data-shape compromise, or reusable UI pattern.
7. Avoid changelog entries in this README. Update the current operating truth instead.

## Frontend Structure

```text
frontend/src/App.tsx                 route-level screen selection
frontend/src/lib/api.ts              API client and envelope handling
frontend/src/lib/types.ts            shared frontend types
frontend/src/components/Shell.tsx    app navigation shell
frontend/src/components/DataTable.tsx reusable table primitive
frontend/src/components/DetailPanel.tsx reusable record inspector
frontend/src/pages/Dashboard.tsx     health and global search
frontend/src/pages/ResourcePage.tsx  common list/detail workflow page
frontend/src/pages/TablesPage.tsx    generic table bridge
frontend/src/styles.css              app styling
```

## Backend Structure

```text
backend/app/main.py                  FastAPI app, CORS, router registration
backend/app/context.py               backend mode selection and service wiring
backend/app/schemas.py               request payload schemas
backend/app/serializers.py           dataclass/dict response helpers
backend/app/routers/                 workflow and table routes
```

## Notes For Feature Work

When expanding a workflow, start with the user task rather than the table. For example, "attach product to live order" should become a typed endpoint and React interaction, even if it currently maps onto several service calls behind the scenes.

Use the existing Python service layer as the source of business behavior until that behavior is deliberately moved into cleaner backend modules. Keep new frontend code small, typed, and explicit about the API shape it expects.

