# Expected files and why the app may look broken

Availability subtask creation requires root `employee_subtask.py`, `employee_subtask_form.js`, `employee_subtask_form.css`, and the `tzdata` dependency in `requirements.txt`. The capacity report generator inlines the new form assets; regenerate it after edits. `employee_worklog.py` registers the protected routes. See [Jira subtask creation](JIRA_SUBTASK_CREATION.md).

Monthly Jira tally export also needs root `worklog_tally.py` and the ReportLab
dependency from `requirements.txt`. Rebuild the capacity report after changing
the shared calendar assets. See [Monthly worklog tally](WORKLOG_TALLY.md).

Some assets are **expected by the report server but may be missing** after a fresh clone. That can make the report index look plain, the "Dashboard" link return 404, or **icons show as empty boxes** in the sidebar and reports.

The personal worklog manager requires root `employee_worklog_manage.js` and `employee_worklog_manage.css`. The report also needs `employee_capacity_modal_links.js` for shareable detail/form URLs. `employee_worklog.py` serves it at `/api/employee-capacity-utilization/worklog/manage.js` for My Day; `generate_employee_capacity_utilization_report.py` also inlines it into the Availability report. Include this asset when deploying, and regenerate the capacity report after edits. See [worklog management](JIRA_WORKLOG_SIGNIN.md#delete-your-own-logged-hours).

## 1. `dashboard.html`

- **Expected:** The nav and root URL expect a report at `report_html/dashboard.html` (or `dashboard.html` in the project root, which sync copies into `report_html`).
- **If missing:** The "Dashboard" link leads to 404, and the server suggests opening `/report_html/` instead of `/dashboard.html`.
- **Fix:** Copy the template into the reports folder:
  ```powershell
  copy "D:\JIRA SCRIPT\dashboard_template.html" "D:\JIRA SCRIPT\report_html\dashboard.html"
  ```
  Restart the server and open http://127.0.0.1:3000/ — you should be redirected to the dashboard.

## 2. Material Symbols icon font (`report_html/fonts/material-symbols-outlined.woff2`)

- **Expected:** `report_html/material-symbols.css` uses a self-hosted font at `report_html/fonts/material-symbols-outlined.woff2` so icons (sidebar, buttons, etc.) render without calling Google.
- **If missing:** The font request returns 404 and **icons appear as empty squares or missing glyphs**; the rest of the page can look unstyled or “wrong.”
- **Fix (option A – recommended):** The repo’s `material-symbols.css` includes a **CDN fallback**. If the local font is missing, the browser loads the font from Google’s CDN and icons should still display. No extra steps unless you want to self-host.
- **Fix (option B – self-host):** Create the fonts folder and add the woff2 file:
  1. Create folder: `report_html\fonts`
  2. Download the [Material Symbols Outlined variable font](https://fonts.google.com/icons?selected=Material+Symbols+Outlined) (e.g. from [Google Fonts](https://fonts.google.com/icons) or [Fontsource](https://fontsource.org/fonts/material-symbols-outlined)) and save as `material-symbols-outlined.woff2` in that folder.

After adding or fixing these, restart the report server and refresh the browser.

## 3. Release readiness design prototype

- **Expected:** product_release_readiness_design.html and
  product-release-readiness-design.js in the project root.
- **If missing:** /settings/product-releases/readiness-design returns 404 or the
  page loads without interactive checklist behavior.
- **Fix:** Restore both files from the repository and restart python run_server.py.

## Canonical refresh storage maintenance

`azure_deploy_storage.py` supports manual opt-in cleanup of inactive Azure deployment
ZIPs before deployment. It is exercised by `tests/test_azure_deploy_storage.py`.

`canonical_storage.py` must ship beside `report_server.py`. It handles optional Full
Refresh snapshot replacement and VACUUM without deleting user-maintained tables.
Verification: `tests/test_canonical_storage.py`. See
[canonical refresh operations](CANONICAL_COLOSSAL_FETCH_IMPLEMENTATION_PLAN.md#full-refresh-snapshot-replacement-and-disk-reclamation).

Team Worklog Hours requires `generate_team_worklog_hours_report.py` and `team_worklog_hours.js`; the generated `team_worklog_hours_report.html` is served through the shared report server.

Team Worklog Hours live updates also require `team_worklog_live.py`, `worklog_tally.py`, and `live_rlt_leave.py`.

## R&D Release Review

- `deploy/product_releases_gateway/` contains the standalone App Service gateway and Python requirements for the public Product Releases hostname.
- `release_review.py` and `release_review/` provide both viewer entry points and the shared manager. Provision the private seed and poster in EPR runtime storage. The Azure workflow checks the assets during packaging.
- Release Review inventory and temporary uploads belong in the private runtime data directory. The original MP4s and Windows source mapping stay outside the Git checkout. See [R&D Release Review](RD_RELEASE_REVIEW.md).

- `release_review_sharepoint.py` provides Microsoft Graph media reads and uploads. The generated `managed-media.json` and any server-side `approved-managed-media.json` remain private runtime inputs.

- Private Azure App Service playback copies live under the EPR Release Review data directory and are served through authenticated media routes.
