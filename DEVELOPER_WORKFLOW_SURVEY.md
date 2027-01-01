# Developer workflow survey

The standalone survey is intentionally separate from EPR's existing reports and databases. The question config contains the 11 approved statements and hypothetical examples. All paths are protected by existing Atlassian EPR authorization; no new users, public access or account/role changes are created.

## Routes and access

- `/developer-workflow-survey.html` — signed-in active, approved EPR users only.
- `/developer-workflow-survey/hero-illustration.svg` — same access.
- `GET /api/developer-workflow-survey/status` — current account's submission status only.
- `POST /api/developer-workflow-survey/submit` — exact member POST allowlist, existing same-origin/CSRF gate, all 11 questions required and server-validated.
- `/settings/developer-workflow-survey-results` and `GET /api/admin/developer-workflow-survey/results` — existing owner-superadmin only. Aggregate counts, no row-level responses, raw identifiers, timestamps or free text.

The existing EPR OAuth session identifies accounts. HMAC with a private generated key provides one response per authorized account without raw IDs or names in answer records. Existing EPR access and mutation logs may still associate route activity with an account. No absolute anonymity claim. Other text is stored privately (max 200 characters) and not exposed by aggregate routes. Do not enter personal names, customer records or credentials.

## Storage

A newly created private directory `worklog_requests/developer_workflow_survey` alongside the capacity DB on the existing persistent volume. On Azure the service fails closed unless this resolves under `/home/data`. New private files contain an HMAC key, a locked atomic JSON store, and a lock file. The existing worklog_requests gitignore exclusion applies. No existing report DB, schema, migration or data is modified. The service disables only survey routes if source/configuration is missing; unrelated reports remain available.

## Deploy and verify

Deploy exclusively through the existing Azure App Service workflow after merged, reviewed source. This workflow activates temporary maintenance across EPR. The isolated patch touches only two existing Python files plus new survey source and tests. Verify maintenance reopens the app, `/healthz` returns 200, anonymous requests are denied, authorized account can load all questions and image, owner aggregate page works. Do not submit test answers on production. If deployment does not reopen as expected, use existing workflow reopen/rollback procedures; do not delete or reset any data.

## Test

Run the existing `tests/test_epr_auth.py` suite, the new `tests/test_developer_survey.py`, and `tests/run_developer_survey_browser.py` with the local Playwright browser. Tests use temporary storage and synthetic account identities. No network requests to Jira are needed.
