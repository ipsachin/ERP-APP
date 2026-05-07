# Liquimech Project Management Suite

Liquimech ERP is a desktop project-management and operations app for Liquimech's engineering workflow. It is built with Python and Tkinter, and supports both workbook-backed local use and online use through a PostgREST API.

This README is living project documentation. Keep it focused on the current architecture, operating procedures, and maintenance notes. Use git history, release notes, or pull request descriptions for chronological changelogs.

## Product Scope

The app manages the main records used across Liquimech projects:

- assemblies and modules
- products and product-to-module links
- live orders and projects
- project tasks, dependencies, and schedules
- parts and purchasing details
- work orders and completed jobs
- document attachments
- PDF reports and email workflows
- global search, saved views, audit/activity lookup, CSV import/export, and health checks

The first screen is the operational dashboard. The primary navigation opens the module, product, project, parts, scheduler, job-card, completed-job, and report workflows.

## Runtime Modes

The app supports two runtime data modes:

- `online`: records and attachments are read and written through a PostgREST service.
- `local`: records are read and written to a local Excel workbook.

`online` is the preferred mode for shared data. `local` remains useful for development, offline work, and workbook import/export scenarios.

Direct PostgreSQL access is not a desktop runtime mode. The desktop app should talk to the database through the API layer.

## Repository Map

| Path | Purpose |
| --- | --- |
| `main.py` | Application entry point, root window, navigation, online refresh controls, and app-level services. |
| `app_config.py` | Runtime constants, environment loading, backend selection, updater settings, and operational limits. |
| `storage.py` | Repository adapters for workbook, PostgreSQL migration helpers, and PostgREST-backed online mode. |
| `services.py` | Domain service layer for modules, products, projects, dependencies, documents, job records, and workspace tools. |
| `reports.py` | PDF generation and email/report orchestration. |
| `ui_common.py` | Shared UI primitives, page base class, dirty-state helpers, and common widgets. |
| `ui_modules.py` | Assembly/module management UI. |
| `ui_products.py` | Product management UI. |
| `ui_projects.py` | Live order/project management UI. |
| `ui_parts.py` | Parts catalog UI. |
| `sql/postgres_schema.sql` | PostgreSQL schema, indexes, document blob table, and app change-log triggers. |
| `scripts/` | Migration, validation, health-check, and utility scripts. |
| `assets/` | Shipped images and UI assets. |
| `workspace/` | Runtime data, saved views, exports, temp files, and local workbook/document folders. |
| `Liquimech ERP.spec` | PyInstaller release build configuration. |
| `installer.iss` | Windows Inno Setup installer definition. |

## Local Development

Create and activate a virtual environment:

```bash
python3 -m venv .venv
source .venv/bin/activate
```

Install dependencies:

```bash
pip install -r requirements.txt
```

Run the app:

```bash
python main.py
```

Regenerate `requirements.txt` after dependency changes:

```bash
python generate_requirements.py
```

The generator scans the Python files, resolves installed package names where possible, and rewrites `requirements.txt` with pinned versions. Review the diff before committing the regenerated file.

## Configuration

Copy the example environment file when setting up a new machine:

```bash
cp .env.example .env
```

Common settings:

| Variable | Use |
| --- | --- |
| `ERP_DATA_BACKEND` | `online` for PostgREST mode, `local` for workbook mode. |
| `ERP_API_BASE_URL` | Base URL of the PostgREST service, such as `http://127.0.0.1:3000` or the DigitalOcean App Platform URL. |
| `ERP_API_PREFIX` | Optional API path prefix. Leave blank when PostgREST is mounted at the service root. |
| `ERP_WORKBOOK_PATH` | Workbook path used in local mode and by migration scripts. |
| `PGHOST`, `PGPORT`, `PGDATABASE`, `PGUSER`, `PGPASSWORD` | PostgreSQL connection values used by migration and validation scripts. |
| `PGSSLMODE` | Usually `verify-full` for DigitalOcean PostgreSQL. |
| `PGSSLROOTCERT` | Path to the PostgreSQL CA certificate. |
| `PGCONNECT_TIMEOUT` | Connection timeout for PostgreSQL scripts. |

Example online configuration:

```bash
ERP_DATA_BACKEND=online
ERP_API_BASE_URL=https://your-postgrest-service.ondigitalocean.app
ERP_API_PREFIX=
```

Expected behavior in online mode:

- the window title shows `[Online]`
- the status bar shows a PostgREST connection label
- workbook create/open buttons are disabled
- data reads and writes go through HTTP to PostgREST

## Data Model

The app historically uses Excel sheet names internally. Repository adapters map those sheet names to database tables when running online.

| Workbook sheet | PostgreSQL table |
| --- | --- |
| `Parts` | `parts` |
| `Modules` | `modules` |
| `Tasks` | `tasks` |
| `Components` | `components` |
| `Documents` | `documents` |
| `Products` | `products` |
| `ProductModules` | `product_modules` |
| `ProductDocuments` | `product_documents` |
| `Projects` | `projects` |
| `ProjectModules` | `project_modules` |
| `ProjectTasks` | `project_tasks` |
| `ProjectDocuments` | `project_documents` |
| `WorkOrders` | `workorders` |
| `CompletedJobs` | `completed_jobs` |
| `CompletedJobLines` | `completed_job_lines` |

Attachment bytes are stored in `document_blobs`. Document rows reference database-backed files with a URI such as `db://Documents/<id>/filename`.

Online change detection uses `app_change_log`. PostgreSQL triggers write to this table when app tables are inserted, updated, or deleted.

## Workspace Tools

The desktop shell exposes shared productivity tools from the `File` and `Help` menus.

| Tool | Menu | Purpose |
| --- | --- | --- |
| Global Search | `File > Global Search` | Search across parts, assemblies, products, live orders, work orders, and document records. |
| Saved Views | `File > Saved Views` | Save and reopen common global-search queries. Saved views live in `workspace/saved_filters.json`. |
| Recent Activity | `File > Recent Activity` | Show recent database changes from `app_change_log` when running online. |
| Audit History | `File > Audit History` | Show change-log entries for a selected table and record key. Search results also include an Audit button. |
| CSV Export | `File > Export Table to CSV` | Export one app table using the current sheet/table headers. |
| CSV Import | `File > Import Table from CSV` | Upsert rows into one app table from a CSV with matching headers. |
| Health / Sync Status | `Help > Health / Sync Status` | Show backend, connection, active page, unsaved-edit state, latest change ID, and log path. |

Global Search can also be opened from the dashboard header. Search results can open assemblies, products, live orders, parts, and job-card related records.

CSV import uses the first column of the selected sheet as the record key. Existing rows with the same key are updated; new keys are inserted. Use a backup or staging database before large imports.

Document panels for assemblies, products, and projects include `File Info`. In online mode this reads metadata from `document_blobs`; in local mode it falls back to the local file path when available.

## Online Deployment

The online architecture is:

```text
Desktop app -> PostgREST API -> PostgreSQL
```

Use `scripts/test_api_health.py` to verify the API is reachable:

```bash
python scripts/test_api_health.py
```

Use `scripts/test_postgres_connection.py` to verify secure PostgreSQL connectivity for migration and maintenance scripts:

```bash
python scripts/test_postgres_connection.py
```

For DigitalOcean PostgreSQL:

- download the CA certificate and point `PGSSLROOTCERT` to it
- use `PGSSLMODE=verify-full`
- allow your development IP only when needed
- prefer private database access from the API service for production deployments

## Migration Workflow

Run migrations against a backup or staging database first. The schema is designed to be additive where possible, but database triggers affect all clients writing to the same tables.

Apply the PostgreSQL schema:

```bash
python scripts/migrate_workbook_to_postgres.py --schema-only
```

Validate the workbook before import:

```bash
python scripts/validate_workbook_schema.py
```

Or run the importer preflight:

```bash
python scripts/migrate_workbook_to_postgres.py --preflight-only
```

Import workbook rows into PostgreSQL:

```bash
python scripts/migrate_workbook_to_postgres.py --truncate-first
```

`--truncate-first` clears the target app tables before re-importing. Use it for development or planned cutovers, not against live data unless that is intentional.

Migrate document attachments after row import:

```bash
python scripts/migrate_document_attachments_to_postgres.py
```

The attachment script reads local file paths from `documents`, `product_documents`, and `project_documents`, uploads file bytes into `document_blobs`, and rewrites document `FilePath` values to database URIs.

Recommended post-migration checks:

- open assemblies and confirm modules, tasks, components, and documents load
- open products and confirm product modules, product documents, and work orders load
- open live orders and confirm project modules, tasks, documents, and completed jobs load
- open a migrated attachment
- add a new attachment in online mode, refresh, and open it again
- verify an older app build can still save records if any users have not upgraded yet

## Change Refresh Behavior

The app does not periodically overwrite the active screen. That avoids clobbering edits while a user is typing.

Online mode uses a more deliberate refresh model:

- pages track whether the current form has unsaved edits
- the status strip shows an unsaved-edits indicator for the active page
- navigation warns before leaving a dirty page
- manual refresh checks for unsaved edits before reloading data
- online change checks read `app_change_log` so the app can detect remote updates without full-table scans

If a page reports that remote data has changed, the conflict dialog lets the user refresh the page, overwrite with the current form values, or cancel and keep editing.

The refresh throttle is configured by `ONLINE_CHANGE_CHECK_MIN_SECONDS` in `app_config.py`.

## Operational Notes

Application exceptions are written to a rotating log file:

```text
workspace/temp/liquimech_erp.log
```

Attachment uploads are limited by `MAX_ATTACHMENT_BYTES` in `app_config.py`. The current default is 25 MB.

Change-log retention is configured by `CHANGE_LOG_RETENTION_DAYS`. The online repository can prune old `app_change_log` records during normal operation.

Saved global-search views are written to:

```text
workspace/saved_filters.json
```

When applying schema changes to a live database:

- back up the database first
- test the migration against staging
- check PostgREST role permissions after adding triggers or tables
- verify old app builds can still write if they remain in use
- deploy the new app only after the API schema cache has been refreshed

If old builds fail after adding `app_change_log` triggers, check whether the database role used by PostgREST can insert into `app_change_log`. The fix is usually explicit grants or a carefully reviewed `SECURITY DEFINER` trigger function.

## Packaging

Release builds should use the spec file:

```bash
pyinstaller "Liquimech ERP.spec"
```

On Windows, this form is often more reliable:

```bat
python -m PyInstaller ".\Liquimech ERP.spec"
```

The project is configured as a PyInstaller `--onedir` build. Distribute the full output folder, not just the executable.

Build output is written to:

```text
dist/
```

PyInstaller does not cross-compile. Build Windows executables on Windows and macOS app bundles on macOS.

## Windows Installer

The Windows installer is defined in `installer.iss` and expects this file:

```text
dist\Liquimech ERP\Liquimech ERP.exe
```

The installer installs to:

```text
%LOCALAPPDATA%\Liquimech\LiquimechERP
```

This keeps runtime writes out of `Program Files`.

Build the installer on Windows by compiling `installer.iss` in Inno Setup, or run:

```bat
ISCC installer.iss
```

The generated installer is written to:

```text
installer\
```

macOS can compile the Inno Setup script with Docker if the Windows PyInstaller output already exists:

```bash
docker run --rm -i -v "$PWD:/work" amake/innosetup installer.iss
```

This only packages an existing Windows build. It does not create the Windows executable.

## Updates

The built-in updater can check GitHub Releases, compare versions, download the configured installer asset, and launch it for the user on Windows.

Updater configuration lives in `app_config.py`:

- `GITHUB_RELEASE_OWNER`
- `GITHUB_RELEASE_REPO`
- `GITHUB_RELEASE_ASSET_NAME`
- `GITHUB_RELEASE_CHECK_INTERVAL_SECONDS`

Release tags should use a version-like format such as `v1.0.1`. The uploaded installer asset name must match `GITHUB_RELEASE_ASSET_NAME`.

Automatic startup checks are rate-limited. Users can skip a specific release, and automatic checks remain quiet until a newer version is published.

## Release Checklist

Use this checklist for release preparation:

1. Update `VERSION` if needed.
2. Activate the project virtual environment.
3. Run the app locally and check the main workflows.
4. Run `python generate_requirements.py` if dependencies changed, then review `requirements.txt`.
5. Build with PyInstaller using `Liquimech ERP.spec`.
6. For Windows, confirm `dist\Liquimech ERP\Liquimech ERP.exe` exists.
7. Compile `installer.iss` if releasing an installer.
8. Test the packaged app before sharing it.
9. Upload the installer to GitHub Releases if this version should be available through the updater.
10. Commit source, configuration, and packaging definitions only. Leave generated artifacts out of git.

## Troubleshooting

Missing Python package:

```bash
pip install -r requirements.txt
```

PostgREST health check fails:

- confirm `ERP_API_BASE_URL`
- confirm the service is deployed and reachable
- check whether `ERP_API_PREFIX` should be blank or set
- restart or reload PostgREST after schema changes

PostgreSQL connection test fails:

- confirm DigitalOcean trusted sources or private networking
- confirm `PGSSLROOTCERT` points to the downloaded CA certificate
- confirm `PGSSLMODE=verify-full`
- check username, password, host, port, and database name

Attachments fail to upload:

- check `MAX_ATTACHMENT_BYTES`
- confirm the source file exists
- confirm the API role can read and write `document_blobs`

CSV import fails:

- confirm the CSV has a header row
- confirm all expected columns for the selected table are present
- confirm key values in the first column are populated
- use CSV exported from the same table as the safest template

Old clients fail after migration:

- check trigger permissions for `app_change_log`
- verify PostgREST role grants
- test writes from the old app version before rolling out schema changes to production

## Git Hygiene

Track:

- application source files
- `requirements.txt`
- SQL schema files
- migration and validation scripts
- `Liquimech ERP.spec`
- `installer.iss`
- shipped assets required by the app

Do not track:

- `.venv/`
- `__pycache__/`
- `build/`
- `dist/`
- `installer/`
- `.DS_Store`
- generated runtime files under `workspace/exports/`, `workspace/temp/`, and document subfolders
- local user state such as `workspace/saved_filters.json` unless a shared default view set is intentionally being added

## Maintenance Guidelines

Update this README when the current setup, architecture, data model, deployment workflow, or operational process changes.

Avoid appending date-stamped status notes here. Prefer:

- pull request descriptions for implementation history
- release notes for user-facing changes
- issue comments for investigation trails
- commit messages for small technical context
