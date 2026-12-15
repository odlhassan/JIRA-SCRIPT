# Azure App Service Deployment

The deployment workflow now uses a persistent maintenance marker to block new app
requests, drain existing responses and tracked report jobs, then reopen only after
the new packaged revision initializes. The waiting page hosts an anonymous Chorr
Police game; it shares the existing instance and uses no new hosting service.
The first rollout requires a manual workflow dispatch with `bootstrap_maintenance`
enabled because the old release has no gate. Later pushes must pass the drain
handshake. Failure/cancellation keeps the app paused. See
[maintenance operations, recovery and limits](MAINTENANCE_GAME.md).

The deploy staging step copies the canonical root Employee Capacity & Utilization
shell into `staging/report_html` and verifies byte equality. Its inlined JS/CSS must
ship together with the server; a read-only package mount must not leave the older
served HTML copy behind. Verify the deployed modal's freshness status after deployment.

For live calendar Jira failures, run **Diagnose Jira worklog reads** manually in
GitHub Actions (`.github/workflows/diagnose-jira-worklogs.yml`). The read-only
`tools/diagnose_azure_worklogs.py` uses the existing publish-profile secret to probe
reporting credentials through SCM. It prints request stages and status codes,
never tokens or response bodies, and creates or changes no worklogs. SCM probes
run in the SCM environment rather than the application worker.

EPR now requires Atlassian sign-in across reports and APIs whenever running in Azure. Existing OAuth settings are reused. Hassan Malik is the bootstrap Admin; approve other signed-in employees through **Admin Settings → Users & access**. Preserve `/home/data/worklog_requests/epr_access` with the existing private OAuth directory. Point health probes at public `/healthz`; protected reports redirect to login. Wildcard CORS is disabled under authentication. No schema migration is required. See [EPR authentication and local verification](EPR_AUTHENTICATION.md).

Calendar worklog writes use personal Atlassian OAuth sessions. Configure `JIRA_OAUTH_CLIENT_ID`, `JIRA_OAUTH_CLIENT_SECRET`, and `JIRA_OAUTH_REDIRECT_URI=https://epreporting.azurewebsites.net/api/jira-auth/callback`; register that callback in the Atlassian app first. Session tokens and one-attempt worklog receipts live under the capacity DB parent's `worklog_requests` directory, normally `/home/data/worklog_requests`. Do not set the local test override `EPR_WORKLOG_ALLOW_SHARED_ACCOUNT` in production. See [Jira worklog sign-in setup](JIRA_WORKLOG_SIGNIN.md). No database schema migration is required.

The EPR Reporting OAuth app and Azure credentials were configured on 2026-10-28. With OAuth configured, `jira_privacy.py` starts an hourly background reporting pass in the existing single Gunicorn worker. It follows Atlassian's account reporting cycle and rate limits, persists reporting state under `/home/data/worklog_requests/oauth`, and erases integration-owned profile references when instructed. Keep that directory private and persistent; no additional scheduler, schema migration, or package dependency is needed.

This project can run on Azure App Service for Linux as a Python 3.11 web app.

## GitHub Actions → production

- **Live URL:** `https://epreporting.azurewebsites.net/`
- Workflow: `.github/workflows/azure-appservice-deploy.yml` (runs on push to `main` or `master`, and manual `workflow_dispatch`).
- The deploy ZIP is built from the **GitHub checkout** after staging (excludes tests, `node_modules`, `handover`, `offline_bundles`, root `backup/`, etc.). **Commit and push every file the running app depends on** — anything not in Git will not ship. Do not rely on unpushed local builds.
- The workflow runs `pip install -r requirements.txt --target staging/.python_packages/lib/site-packages` before zipping. This makes production dependency imports independent of whether Azure creates `/home/site/wwwroot/antenv` during deployment. It also marks `startup.txt` executable before creating the ZIP so App Service can launch it from a read-only `WEBSITE_RUN_FROM_PACKAGE` mount.
- Before uploading the ZIP, the workflow verifies that required startup files and helpers are present in `staging/`, including `startup.txt`, `wsgi.py`, `report_server.py`, `db_journal_mode.py`, `requirements.txt`, and the vendored Gunicorn package.
- **The workflow pins the runner to Python 3.11 (`actions/setup-python@v5`) before vendoring.** App Service runs Python 3.11, and binary wheels are ABI-specific. Vendoring on the runner's default interpreter shipped `_imaging.cpython-312-*.so`, which 3.11 cannot load, so every project-image upload returned HTTP 500 with `ImportError: cannot import name '_imaging' from 'PIL'` even though the `PIL` directory was present. Pure-Python dependencies (Flask, Gunicorn, requests, openpyxl) were unaffected, which is why the failure only surfaced once Pillow was added. The verification step now globs for `_imaging.cpython-311-*.so` instead of only checking that `PIL/` exists, and `pip install` uses `--only-binary=:all:` so no dependency is silently built from source.
- **Backups:** do not commit local backup trees or `*.backup` files (see `.gitignore`). Do not expect backup-only branches to drive production unless you change the workflow deliberately.

## Why a startup command is required

Colossal Refresh replacement now removes historical Jira snapshots in transactions
of at most 5,000 rows, yields briefly between batches for readers, and estimates
compaction space from live SQLite pages. It skips
the separate 30-day retention pass before publication; retention failures on other
refreshes appear as maintenance warnings. See
[replacement diagnostics](CANONICAL_COLOSSAL_FETCH_IMPLEMENTATION_PLAN.md#full-refresh-snapshot-replacement-and-disk-reclamation).
These safeguards do not repair an existing malformed SQLite database. Preserve
settings and manual plans during recovery, and inspect the actual persisted journal
mode: a locked startup pragma can leave an older WAL database in WAL mode. The
application now applies its journal policy before settings initializers open any
connections, and closes that connection immediately. This lets an inherited WAL
database switch to DELETE before startup connections can block the change.
Replacement checks active lifecycle pointers before treating a historical `running`
row as another live job, so an abandoned Fetch cannot indefinitely defer cleanup.
Canonical status writes wait up to 60 seconds for transient reader locks and close
their connections explicitly, preventing a completed report build from losing its
terminal status solely because a reader lasted longer than five seconds.
The cleanup connection uses a 64 MiB cache target with dirty-page spilling disabled
to reduce network-share I/O and avoid exclusive locks before a batch commits.
It uses `secure_delete=FAST` for this connection only, avoiding extra writes to
discarded overflow pages that the subsequent VACUUM removes.
Transient pruning lock/I/O errors are retried up to three times on fresh connections,
resuming committed batches; full disks and corruption still require maintenance.

Azure App Service auto-detects Flask only when the app entrypoint is `app.py` or `application.py` with an `app` callable.

This repo exposes the Flask app from `wsgi.py`, so configure Azure to use the included executable `startup.txt` script.
The startup script runs Gunicorn on Azure's injected `$PORT` with a single worker:

```text
startup.txt
```

Inside `startup.txt`, the script prepends `.python_packages/lib/site-packages` to
`PYTHONPATH` and then execs Gunicorn:

```sh
export PYTHONPATH="$(pwd)/.python_packages/lib/site-packages:${PYTHONPATH:-}"
exec python -m gunicorn --bind=0.0.0.0:${PORT:-8000} --timeout 600 --workers 1 --threads 8 --access-logfile '-' --error-logfile '-' --capture-output wsgi:app
```

Use one worker for production because the app initializes and writes SQLite-backed
settings and canonical-refresh tables during WSGI startup. Multiple workers can race on
those SQLite files during cold start and terminate before the App Service warmup probe
succeeds, causing `ContainerTimeout`, `exit code: 1`, and temporary site blocking. The
`--capture-output` flag sends worker boot exceptions to the App Service log stream.
`PYTHONPATH` includes the workflow-vendored `.python_packages` directory so imports such
as `openpyxl`, `flask`, and `gunicorn` still resolve if the instance starts from a plain
ZIP deployment without an Oryx virtual environment.

## One-time Azure setup

Replace the placeholder values before running:

```powershell
$RESOURCE_GROUP = "jira-reporting-rg"
$PLAN = "jira-reporting-plan"
$APP = "jira-reporting-app"
$LOCATION = "eastus"
```

Create the Linux App Service plan and app:

```powershell
az group create --name $RESOURCE_GROUP --location $LOCATION
az appservice plan create --name $PLAN --resource-group $RESOURCE_GROUP --sku B1 --is-linux
az webapp create --resource-group $RESOURCE_GROUP --plan $PLAN --name $APP --runtime "PYTHON:3.11"
```

Configure the startup command to use the repo script:

```powershell
az webapp config set --resource-group $RESOURCE_GROUP --name $APP --startup-file "startup.txt"
```

Set required app settings:

```powershell
az webapp config appsettings set --resource-group $RESOURCE_GROUP --name $APP --settings REPORT_HTML_DIR=report_html SCM_DO_BUILD_DURING_DEPLOYMENT=true
```

If the app needs Jira-backed refresh features in Azure, also set:

```powershell
az webapp config appsettings set --resource-group $RESOURCE_GROUP --name $APP --settings JIRA_SITE=<your-site> JIRA_EMAIL=<your-email> JIRA_API_TOKEN=<your-token> JIRA_BOARD=<your-board> JIRA_PROJECT_KEYS=<comma-separated-project-keys>
```

## Deploy code

From the repo root:

```powershell
az webapp up --name $APP --resource-group $RESOURCE_GROUP --runtime "PYTHON:3.11" --sku B1
```

If the app already exists and you prefer zip deploy:

```powershell
Compress-Archive -Path * -DestinationPath app.zip -Force
az webapp deploy --resource-group $RESOURCE_GROUP --name $APP --src-path app.zip --type zip
```

## Verify deployment

Open (production example):

```text
https://epreporting.azurewebsites.net/introduction.html
https://epreporting.azurewebsites.net/dashboard.html
https://epreporting.azurewebsites.net/settings/team-capacity-planner
```

The Team Capacity Planner route serves from `REPORT_HTML_DIR` but promotes the
tracked root `team_capacity_planner.html` into that directory if the published
copy is missing or stale. Commit the root HTML source and the server route
change before pushing to `main`; do not rely on an untracked local
`report_html/team_capacity_planner.html` copy for Azure.

Stream logs:

```powershell
az webapp log tail --resource-group $RESOURCE_GROUP --name $APP
```

If the platform log shows `Container has finished running with exit code: 1` during
startup, check the log stream first. The expected healthy boot path is that Gunicorn
continues running after the warmup probe and `/introduction.html` returns HTTP 200. If
the site is temporarily blocked because of repeated cold-start failures, wait for the
reported unblock time, then restart once after the fixed startup command is deployed.

Restart after config changes:

```powershell
az webapp restart --resource-group $RESOURCE_GROUP --name $APP
```

## Modify the persistent SQLite database through SCM/Kudu

Use `azure_scm_sqlite.py` to send a local UTF-8 SQL file to the App Service SCM
endpoint and execute it against a database under persistent `/home`. The script obtains
short-lived publishing credentials through the authenticated Azure CLI; it does not
store credentials in the repository. Temporary `.epr-sqlite-*` runner and SQL files
are removed from `/home/data` after each attempt.

Sign in and preview first (preview is the default and does not execute the SQL):

```powershell
az login
python azure_scm_sqlite.py --resource-group "<resource-group>" --app-name "<app-name>" --sql-file ".\change.sql"
```

Review the database path, SQL SHA-256, statement count, schema-change flag, and
`quick_check_before` result. Then apply the exact same file:

```powershell
python azure_scm_sqlite.py --resource-group "<resource-group>" --app-name "<app-name>" --sql-file ".\change.sql" --apply
```

The default target is `/home/data/assignee_hours_capacity.db`. Override it only with an
absolute persistent path such as `--db-path /home/data/jira_sync_cache.db`. SQL is run
inside `BEGIN IMMEDIATE`; the runner performs SQLite `quick_check` before and after the
statements and rolls back on failure. SQL files cannot include their own transaction
control, `ATTACH`, `DETACH`, `VACUUM`, or `PRAGMA`.

A full database backup is optional because the production capacity database may be
several gigabytes and Azure storage is limited:

```powershell
python azure_scm_sqlite.py --resource-group "<resource-group>" --app-name "<app-name>" --sql-file ".\change.sql" --apply --backup-path "/home/data/backups/assignee_hours_capacity.before-change.db"
```

Only use `--backup-path` after confirming enough free space. Schema-changing SQL is
blocked unless `--allow-schema-changes` is supplied. Before using that flag, complete
the local changelog, authoritative schema snapshot, and production migration steps in
`DATABASE_SCHEMA_MIGRATION_PROTOCOL.md`; this SCM utility does not replace that audit
trail. Stop or quiesce application writers for a long migration to avoid the
60-second SQLite write-lock timeout.

## Notes

- Use Azure App Service for Linux. Microsoft Learn states Python on App Service on Windows is no longer supported.
- The normal local rebuild path currently depends on a populated canonical SQLite run state. Deploying the existing generated `report_html` assets is the safer first release path.
- Keep live mutable EPR data in `/home/data`, not `/home/site/wwwroot`. Set `JIRA_ASSIGNEE_HOURS_CAPACITY_DB_PATH=/home/data/assignee_hours_capacity.db` so deploys do not overwrite the SQLite database. The canonical sync cache also writes SQLite journal files, so set `JIRA_SYNC_DB_PATH=/home/data/jira_sync_cache.db` or allow the server to fall back there when the deployed app root is read-only.
- `report_server.py` trims accidental quotes around `JIRA_ASSIGNEE_HOURS_CAPACITY_DB_PATH`, creates the parent folder before the first SQLite connection, and verifies the folder is writable. If the configured path is not writable, Azure falls back to `$HOME/data/assignee_hours_capacity.db` and writes a warning to stderr instead of killing the Gunicorn worker during import.
- `report_server.py` applies the same writable-path guard to `JIRA_SYNC_DB_PATH`; if the default `jira_sync_cache.db` under `/home/site/wwwroot` cannot be created because `WEBSITE_RUN_FROM_PACKAGE` is read-only, the sync cache initializes under `$HOME/data/jira_sync_cache.db` instead of failing Gunicorn startup.
- Colossal Refresh stores canonical rows in `JIRA_ASSIGNEE_HOURS_CAPACITY_DB_PATH`, but generated report artifacts must still be written/synced from the app root. If a refresh completes but reports look stale, verify the app setting, then check that `canonical_refresh_state.last_success_run_id` points at the newest successful run and restart the app after any setting change.
- If Azure restarts while Colossal Fetch is still acquiring Jira data, the next `/api/canonical-refresh/current` read or new refresh start marks the interrupted Fetch as `failed`. If the durable Fetch snapshot had already completed, recovery preserves the combined run as `fetch_ready` at the `fetch_done` step, clears any orphaned Compute row, and allows **Finish Refresh — Build Reports** to retry without fetching Jira again. Compute eligibility is validated from `canonical_fetch_runs`, so a legacy combined run row previously marked `failed` does not invalidate a completed Fetch snapshot. A second restart during the retry marks only the orphaned Compute as failed and leaves the same Fetch available for another Compute attempt.
- If Azure's package mount is read-only during Colossal Refresh, compatibility artifacts such as `1_jira_work_items_export.xlsx`, `2_jira_subtask_worklogs.xlsx`, `3_jira_subtask_worklog_rollup.xlsx`, `nested view.xlsx`, and `jira_exports.db` are written under `$HOME/data/canonical_artifacts` unless `JIRA_CANONICAL_ARTIFACT_DIR` points somewhere else writable.
- These workbooks are generated from the saved canonical Jira snapshot for compatibility; they are not the Jira fetch source. If `JIRA_EXPORT_XLSX_PATH` or `JIRA_WORKLOG_XLSX_PATH` names a location whose directory is read-only, the compatibility rebuild writes that file name in the writable artifact directory instead. Explicit writable destinations remain supported. A failed build can be retried using the successful saved fetch after the fix is deployed.
- Colossal Compute and canonical report refreshes pass the server's resolved capacity SQLite path to the RLT leave and Employee Performance generators. On Azure this keeps generators on the persistent database used by Fetch even when the configured path falls back from the read-only app package.
- **Generators resolve their own writable output directory (`report_output_paths.py`).** Every generator anchors inputs and outputs to `Path(__file__).resolve().parent`, i.e. the app root — *not* to the process working directory. On a read-only package mount that produced `OSError: [Errno 30] Read-only file system: '/home/site/wwwroot/rlt_leave_report.html'` and failed the whole Compute phase. `report_output_paths.resolve_output_base(script_dir)` mirrors `report_server._canonical_bridge_artifact_base_dir()` exactly: it returns the script directory when writable (unchanged local behaviour), honours `JIRA_CANONICAL_ARTIFACT_DIR`, and otherwise returns `$HOME/data/canonical_artifacts`. Wired into `generate_rlt_leave_report.py` (xlsx/html/md outputs) and `generate_employee_performance_report.py` (`_resolve_runtime_paths(base_dir, output_base)` — xlsx inputs and HTML output move, the DB path does not, because its env var is absolute in production).
  - Setting cwd alone is **not** sufficient and was the first, incomplete attempt at this fix. `_run_script()` / `_run_script_interruptible()` still resolve the child cwd through `_resolve_script_cwd()`, which is correct for any script that does use relative paths, but the generators ignore cwd entirely.
- **Support Center DB falls back to a writable path.** `support_center_sync.resolve_db_path()` routes through `_writable_db_path()`, which keeps `support_center.db` where it is when the directory is writable and otherwise uses `$HOME/data/support_center.db`, **seeding it once from the deployed copy** so packaged support data is not lost. Prefer setting `SUPPORT_CENTER_DB_PATH=/home/data/support_center.db` explicitly, matching the other DB app settings.
- **Compute no longer fails on an unwritable publish target.** `sync_report_html()` at the end of `_run_canonical_compute()` is wrapped; a read-only `report_html` is recorded as `reports.sync_report_html_error` in the run stats and the Compute still completes, because derived tables, Epics Planner sync, and the canonical pointer are already durable in `/home/data`.
- **Promotion prefers the freshly generated copy.** `_resolve_output_html_path()` checks the writable artifact directory before the app root and returns whichever copy is newer, so a rebuild that landed in `$HOME/data/canonical_artifacts` is promoted instead of the stale HTML baked into the deploy package.
- `generate_rlt_leave_report.py` additionally stages its workbook in the system temp directory when `tempfile.mkstemp(dir=<target parent>)` is rejected, and warns (instead of raising) when the final `os.replace` into the target cannot be performed.
- **Known limitation — Compute completes but the live site keeps serving packaged HTML.** With `REPORT_HTML_DIR=report_html` the served directory is `/home/site/wwwroot/report_html`, which the package mount makes read-only, so promotion cannot land there no matter where generators write. DB-backed and API-driven reports do reflect a fresh Compute; static generated HTML does not. To publish generated HTML at runtime, point `REPORT_HTML_DIR` at a writable absolute path (for example `/home/data/report_html`) and seed it once from the deployed `report_html`, then restart the app.
- Report HTML promotion from root files into `report_html` is best-effort on Azure. If a runtime-promoted `report_html` copy has a newer filesystem timestamp than a freshly deployed root report source, `report_server.py` compares file content before deciding to skip promotion so report-only deploys do not keep serving stale HTML. If `WEBSITE_RUN_FROM_PACKAGE` makes `/home/site/wwwroot` read-only, the server logs a warning and serves the packaged `report_html` copy, the known tracked root report source when no `report_html` copy exists, or a generated dashboard fallback under `$HOME/data/generated_reports`, instead of returning HTTP 500/404 for known reports.
- If you later want Azure to rebuild reports dynamically, validate the writable database path, canonical refresh bootstrap behavior, and generated-report sync path first.
- **WAL mode is disabled everywhere (`db_journal_mode.py`).** Azure mounts `/home` over an SMB/CIFS network share, where SQLite WAL mode (`-shm`/`-wal` shared memory) is unreliable and corrupts the database — the canonical refresh then fails at the *Compare cached modification state* stage with `database disk image is malformed`, requiring a manual `sqlite3 .recover` pass to restore the DB. Rather than run two code paths, `db_journal_mode.apply_journal_mode()` now always selects a rollback journal (`PRAGMA journal_mode=DELETE`) on every host — local and Azure — so no `-wal`/`-shm` sidecar files are ever created and local behavior always matches production. All canonical/sync/exports/migration connections route journal-mode selection through this helper. Override: `EPR_FORCE_WAL=1` forces WAL anywhere (debugging only, not recommended).
- **Recovering an already-corrupt production DB** (the code change only prevents *future* corruption): SSH/Kudu into the instance, run `sqlite3 <db> "PRAGMA integrity_check;"` on `assignee_hours_capacity.db` and `jira_sync_cache.db`. If only `jira_sync_cache.db` is malformed, delete it plus its `-wal`/`-shm` siblings and run a full refresh to rebuild the cache. If `assignee_hours_capacity.db` is malformed, recover with `sqlite3 bad.db ".recover" | sqlite3 recovered.db`, verify `integrity_check`, then swap it in (keep the corrupt copy until verified).

## Business Logic

Azure uses the executable `startup.txt` shell script to run `wsgi:app` with one Gunicorn worker. SQLite-backed runtime state must live under persistent `/home/data`, while generated reports and static assets are served from the deployed application root and `report_html`. The startup script prepends the deploy ZIP's `.python_packages` directory to `PYTHONPATH` so Python packages remain available without relying on an instance-local virtual environment. The workflow preserves executable mode before zipping to avoid `Permission denied` failures when `WEBSITE_RUN_FROM_PACKAGE` mounts `/home/site/wwwroot` read-only.

## Business Cases

The Azure deployment hosts the EPR Tool for production users. Persistent DB storage preserves managed projects, seating, page categories, product releases, and canonical Jira refresh data across code deploys and App Service restarts.

## Examples

With `JIRA_ASSIGNEE_HOURS_CAPACITY_DB_PATH=/home/data/assignee_hours_capacity.db` and `JIRA_SYNC_DB_PATH=/home/data/jira_sync_cache.db`, a deploy updates code under the app root while keeping the 3.3GB production SQLite DB and the canonical sync cache intact under `/home/data`. If either setting is accidentally entered with surrounding quotes, the server strips the quotes before opening SQLite. A successful Colossal Refresh then updates canonical tables in `/home/data` and serves regenerated report HTML from the app root.

## Explanations

Azure extracts the deployed app to a runtime directory and starts Gunicorn. Anything outside `/home` is disposable. `/home/site/wwwroot` may be affected by deployment packaging, so live mutable SQLite files should use `/home/data`; report HTML remains served through the application root and `report_html`.

## Front-end UI Fields

No Azure-only UI fields are added. Relevant production screens are `/settings/canonical-refresh`, report pages under `report_html`, and settings pages that read/write the persistent capacity DB.

- **"Create DB backup before Full Refresh" is not shown.** The `/settings/canonical-refresh` page used to expose a checkbox that copied the entire multi-GB capacity DB into `backups/canonical_refresh/` before a Full Refresh. This filled production disk, so the control was removed from the UI. `_start_canonical_refresh_async()` still forces `should_create_backup = False` regardless of the request payload, so no full-DB backup is written by this workflow. The backup helper (`_create_canonical_refresh_db_backup`) and API fields (`db_backup_requested`, `db_backup_created`, `db_backup_path`) remain for compatibility but are inert.

## Script Files

- `startup.txt` — production shell startup script, Gunicorn command, and `.python_packages` import path.
- `wsgi.py` — Flask app entry point.
- `report_server.py` — server routes, DB path resolution, refresh orchestration, and report serving.
- `db_journal_mode.py` - shared SQLite journal-mode helper imported during WSGI startup.
- `azure_scm_sqlite.py` — local Azure CLI/SCM controller that uploads SQL and invokes the remote runner.
- `azure_scm_sqlite_runner.py` — standard-library-only transactional SQLite runner uploaded temporarily to `/home/data`.
- `.github/workflows/azure-appservice-deploy.yml` — GitHub Actions deployment packaging, dependency vendoring, and executable startup mode preservation.
- `AZURE_APP_SERVICE.md` — Azure operations runbook.

## Dependent & Impacted Files

`maintenance_service.py`, `azure_deploy_maintenance.py`, `maintenance/`,
`app-shortcuts.js`, `wsgi.py` and `startup.txt` implement the public shell, private
shortcut, drain and readiness path. The workflow owns the persistent
`/home/data/deployment-maintenance.json` marker and packages DEPLOYMENT_REVISION.
Keep one instance/one worker; the room and drain counter are process-local.
The deployment asset check also requires `maintenance/motion.js`, which the shell
loads before game.js. It handles display-frame prediction/interpolation without
adding server processes or raising the regular network heartbeat frequency.

`generate_assignee_hours_report.py`, canonical refresh generators, report HTML outputs, and SQLite-backed settings modules depend on the Azure DB path being persistent and writable. `requirements.txt` is also a production dependency because the workflow vendors it into `.python_packages` for ZIP startup.

## Table Schema

Azure does not define new tables directly. It hosts SQLite tables from `assignee_hours_capacity.db`, including managed project/settings tables, canonical refresh tables, seating planner tables, page/category tables, and product release tables.

## Data Flow

1. GitHub Actions packages tracked code and its revision, enables maintenance and
   waits for active responses/report jobs before deploying to Azure.
2. Azure starts the outer maintenance gate in `wsgi:app` through `startup.txt`,
   then initializes the reporting app behind it. Matching ready revision plus
   deployment ownership allows the workflow to reopen the app.
3. Azure runs executable `startup.txt`; the script prepends `.python_packages/lib/site-packages` to `PYTHONPATH` and starts Gunicorn.
4. `report_server.py` resolves, normalizes, and validates `JIRA_ASSIGNEE_HOURS_CAPACITY_DB_PATH` and `JIRA_SYNC_DB_PATH`.
5. Runtime settings and canonical refresh data are read/written in `/home/data/assignee_hours_capacity.db`.
6. Canonical sync-cache state is read/written in `/home/data/jira_sync_cache.db` when the app root is read-only or that path is configured explicitly.
7. Generated reports are synced into the app-served `report_html` path during local builds and deployment packaging; runtime promotion is skipped with a warning when Azure's package mount is read-only, known root report sources remain servable as a fallback, and Dashboard can be regenerated into `$HOME/data/generated_reports/dashboard.html`.

## Full Refresh disk reclamation

For a full drive, an explicitly authorized manual Actions run may enable
`clean_inactive_packages`. Before uploading the new ZIP, `azure_deploy_storage.py`
reads `/home/data/SitePackages/packagename.txt`, validates that its active ZIP exists,
then deletes only sibling inactive `*.zip` files. It rejects unsafe paths and never
traverses database or backup directories. This removes stored rollback ZIPs; past code
remains recoverable from Git. The option defaults off and never runs on normal pushes.
Production workflow runs are serialized to avoid overlapping cleanup and deployment.
Tests: `python -m unittest tests.test_azure_deploy_storage tests.test_azure_deploy_contract`.

When Azure rejects the deployment, the workflow runs a failure-only diagnostic step.
It reads the latest SCM deployment log and runs read-only `df`/`du` checks for persistent
storage, package storage and temporary deployment space. Publishing credentials stay
in the Actions secret and are redacted from diagnostic output. These checks do not
remove databases, backups or deployment packages.
SCM disk checks run as separate commands without shell quoting or separators because
its command API parses arguments itself. Log requests first resolve the latest deployment ID.
The data-directory probe reports each immediate file and folder, so a full persistent
volume can be diagnosed without conflating the main DB, backups, sync cache and packages.

Colossal Refresh offers **Replace previous fetched Jira data and reclaim disk space**
(checked in the settings UI, complete Full Refresh only). After successful Compute,
`canonical_storage.py` removes old canonical snapshots and attempts in-place VACUUM;
manual settings/plans and separate cache databases remain. Deploy this module alongside
`report_server.py`. API callers retain history unless they explicitly send
`replace_previous_data: true`. There is no SQLite schema change.

The new snapshot, deletion journal, and compaction require spare disk capacity. A
conservative VACUUM preflight requires twice the estimated live-page size free. If it
fails or the DB is locked, reports remain successful and the settings page/API result
shows maintenance pending. An already-full drive needs temporary headroom first.
See [canonical refresh storage maintenance](CANONICAL_COLOSSAL_FETCH_IMPLEMENTATION_PLAN.md#full-refresh-snapshot-replacement-and-disk-reclamation).

On Azure SMB, truncating a SQLite file can retain the old server allocation even
when its logical length shrinks. After VACUUM, an isolated `canonical_storage.py
--trim-cifs DATABASE` process holds `BEGIN EXCLUSIVE`, queries the server allocation,
temporarily extends EOF over the unused tail, punches only that tail, and restores
EOF in `finally`. It verifies the original byte prefix with SHA-256 and queries
allocation again. It never renames the live database. Other filesystems skip this
CIFS-only step. Failure is a visible maintenance warning; reports stay published.
The subprocess avoids releasing SQLite locks held by other server connections
when a raw descriptor closes. Do not kill this maintenance helper mid-operation.

When report HTML promotion cannot write to Azure's read-only package, GET report
routes now serve the selected rebuilt source directly, even if an older packaged
`report_html` copy exists. Tests in `tests/test_report_html_promotion.py` cover both
read-only temp-file creation and failed atomic promotion. This prevents a successful
Compute from leaving the browser on stale packaged report content.

## R&D Release Review

Before promoting the [R&D Release Review](RD_RELEASE_REVIEW.md) to production, verify these settings on the approved EPR environment.

- Configure `EPR_RELEASE_REVIEW_BLOB_URL` for the approved HTTPS storage account endpoint and `EPR_RELEASE_REVIEW_CONTAINER` for the private container. Disable anonymous blob access. Grant the App Service system-assigned identity **Storage Blob Data Contributor** scoped to that container. EPR uses managed identity and its own authenticated range proxy.
- Set `EPR_RELEASE_REVIEW_DATA_DIR=/home/data/release_review_data` if the capacity database is stored outside the persistent `/home/data` directory. The default is a sibling directory of the capacity database. Back up the inventory with other mutable EPR state. Retain the single Gunicorn worker and single App Service instance for atomic JSON and upload state.
- `EPR_RELEASE_REVIEW_MAX_BYTES` defaults to 536870912 bytes. The server accepts 4 MiB chunks over the existing origin. Confirm App Service has capacity for temporary files during upload and validation. EPR cleans up canceled transfers and expired incomplete transfers when a new upload begins. Use container soft delete and the approved rollback retention policy. Remove only assets confirmed to be unreferenced by the inventory after the retention window. A timed-out process can also leave an unreferenced validated Blob or a local staging file.
- Transfer the normalized private `seed.json` and overview `poster.jpg` to the Release Review data directory through the approved EPR operator path. Keep both files outside Git. The first authorized inventory request seeds the review. On staging, sign in as superadmin, attach the full achievements film from the handoff and the approved original feature MP4s. Compare each recording to the feature and review for customer and operational details before attaching. Preserve duration and narration. When needed, encode as H.264/AAC MP4 with fast start. Leave uncertain or unavailable items in More features. Record source status and verify each attachment before counting it.
- As an approved EPR viewer, open `/release-review` on desktop and mobile, start the overview and feature videos, seek in each video and confirm a `206 Partial Content` response with `Content-Type: video/mp4`. Verify the 79 seed rows and the two month hits for one feature spanning October and November. Repeat as a signed-out visitor on /release-review and verify the published catalog and video ranges. Confirm the separate Product Releases gateway omits Published entries, the showcase API, and showcase media. Verify that signed-out visitors and ordinary EPR admins cannot manage assets. Validate create, edit, upload, preview, publish, replace, failed replacement, removal and audit in staging before using the standard Azure deploy workflow.

### SharePoint or OneDrive for Business media

- Set `EPR_RELEASE_REVIEW_SHAREPOINT_DRIVE_ID` to the approved Microsoft Graph drive ID and `EPR_RELEASE_REVIEW_SHAREPOINT_FOLDER` to the drive-relative path of `managed_folder`. The EPR managed identity needs an explicitly assigned Microsoft Graph application grant for the chosen site or library. Scope read and write access to the media destination. Test download and upload session creation with the same identity before deployment.
- The synced Windows path can be used for local verification. The hosted service reads from the Microsoft 365 library using Graph. Verify the copied files exist in the online library before rollout.
- Copy a reviewed subset of the private `managed-media.json` into EPR's persistent data directory as `approved-managed-media.json`. Include the `overview` entry after verifying the online copy. An approved entry attaches to its feature once. A deleted attachment stays removed on later startups. The viewer receives only EPR playback routes.
- In the hosted EPR test environment, sign in as a viewer, play and seek the two largest original files, and verify a range response. As superadmin, attach a video and verify the uploaded item goes into the feature's product subfolder. The achievements film uses the Overview folder. Recorded replacements use new item IDs and preserve previously attached files.

### Private EPR App Service media

1. Run the EPR media storage preflight and confirm the persistent mount has room for the selected recordings. The manager rechecks free bytes before starting a batch or individual upload.
2. On a fresh deployment, open `/release-review/manage` as an EPR superadmin. Initialize the private catalog with the prepared `seed.json` and `poster.jpg`. The recordings and catalog are stored in the persistent `/home/data/release_review_data` tree outside the app package.
3. Select the local `managed_folder` in Upload managed recordings. The manager maps feature file prefixes to seed keys and maps the Overview directory to the achievements film. Re-run a partial batch to pick up missing attachments.
4. Verify normal EPR viewers can start and seek in the largest videos. Retain the private OneDrive source copies and manage media storage retention with the EPR application.

### Product Releases hostname

The main EPR deployment serves `/product-releases`, `/product-releases/<product>`, and `/product-releases/<product>/YYYY-MM-DD` from the shared Release Review module. Deploy that change before setting up the optional `releasenotes.azurewebsites.net` app.

The second app runs only the gateway in `deploy/product_releases_gateway/`. It maps `/<product>` and `/<product>/YYYY-MM-DD` to their EPR routes and forwards the public viewer assets, catalog and approved feature-video range requests. It forwards no session cookies or authorization and follows no upstream redirects. EPR checks publication on each media read. Keep the EPR inventory, Azure or SharePoint credentials, and management routes on the primary app.

In an authenticated Azure CLI session, look up EPR's resource group and dedicated Linux App Service plan. Check current CPU, memory, and instance scaling in Azure before sharing the plan, since the gateway shares compute and relays video traffic. Create the new app on that existing plan only after Azure confirms the name `releasenotes` and the plan has capacity. The exact hostname requires the original global hostname format. Azure portal creation can assign a hashed hostname by default. Inspect the hostname that Azure returns before deploying the gateway.

From the repository root, with the existing EPR resource group and plan name assigned to `$eprResourceGroup` and `$eprPlan`:

```powershell
az appservice plan show --resource-group $eprResourceGroup --name $eprPlan --query "{sku:sku.name,linux:reserved,instances:sku.capacity}"
$releaseHostname = az webapp create --resource-group $eprResourceGroup --plan $eprPlan --name releasenotes --runtime "PYTHON:3.11" --query defaultHostName -o tsv
if ($LASTEXITCODE -ne 0 -or $releaseHostname -ne "releasenotes.azurewebsites.net") { throw "Azure did not allocate the requested release-notes hostname." }
az webapp config appsettings set --resource-group $eprResourceGroup --name releasenotes --settings SCM_DO_BUILD_DURING_DEPLOYMENT=true --output none
az webapp config set --resource-group $eprResourceGroup --name releasenotes --startup-file "gunicorn --threads 4 --timeout 120 --bind 0.0.0.0:8000 gateway:app" --output none
$releaseGatewayZip = Join-Path ([System.IO.Path]::GetTempPath()) ("epr-release-gateway-" + [guid]::NewGuid() + ".zip")
Compress-Archive -Path deploy/product_releases_gateway/gateway.py,deploy/product_releases_gateway/requirements.txt -DestinationPath $releaseGatewayZip
az webapp deploy --resource-group $eprResourceGroup --name releasenotes --src-path $releaseGatewayZip --type zip
```

In the EPR manager, confirm the Release date on the existing Public feature before sharing a dated link. In a signed-out browser, open `https://releasenotes.azurewebsites.net/omnichat` and confirm that the release date is listed with its video. Open the date link and verify the URL, the release's feature list, and video playback and seeking. The management and overview endpoints return 404 on the gateway. Internal viewers and managers sign in on the main EPR site.

After deployment verify /release-review, board.css, board.js, showcase inventory and video ranges signed out. Confirm /release-review/manage redirects to login and its API returns 401.
